"""Codebase & experimental data ingestor: Python AST + TS/JS/C++ structure, module DAG, YAML configs, CSV/JSON metrics."""
from __future__ import annotations

import ast
import csv
import json
import re
from pathlib import Path

from ..models import CodeAnchor, EvidenceGraph, EvidenceItem, TableAsset

_SKIP_DIRS = frozenset(
    {
        ".git",
        ".venv",
        "venv",
        "node_modules",
        "__pycache__",
        "dist",
        "build",
        ".scholar-deck",
        ".mypy_cache",
        ".pytest_cache",
        "target",
    }
)
_CODE_EXTS = {".py", ".ts", ".tsx", ".js", ".jsx", ".cpp", ".hpp", ".c", ".h", ".rs", ".go"}
_TS_SYMBOL_RE = re.compile(r"^\s*(?:export\s+)?(?:async\s+)?(?:function|class|interface|type)\s+([A-Za-z_][A-Za-z0-9_]*)")


def _iter_repo_files(root: Path, max_files: int = 80) -> list[Path]:
    if root.is_file():
        return [root]
    out: list[Path] = []
    for p in sorted(root.rglob("*")):
        if any(part in _SKIP_DIRS for part in p.parts):
            continue
        if p.is_file():
            out.append(p)
            if len(out) >= max_files:
                break
    return out


class CodeRepoIngestor:
    id = "code"

    def supports(self, path: Path) -> bool:
        if path.is_file():
            return path.suffix.lower() in (_CODE_EXTS | {".csv", ".json", ".yaml", ".yml"})
        if path.is_dir():
            # Directory containing source code or metrics (not purely a single tex paper folder)
            return any(
                p.suffix.lower() in (_CODE_EXTS | {".csv"})
                for p in _iter_repo_files(path, max_files=30)
            )
        return False

    def ingest(self, path: Path, assets_dir: Path, graph: EvidenceGraph) -> None:
        base_root = path.parent if path.is_file() else path
        files = _iter_repo_files(path, max_files=120)
        code_counter = len(graph.code_anchors)
        tab_counter = len(graph.tables)
        edge_set = set(graph.module_edges)

        for f in files:
            rel = str(f.relative_to(base_root)).replace("\\", "/") if f.is_relative_to(base_root) else f.name
            ext = f.suffix.lower()

            if ext == ".py" and code_counter < 40:
                try:
                    src = f.read_text(encoding="utf-8", errors="ignore")
                    tree = ast.parse(src)
                except Exception:
                    continue
                lines = src.splitlines()
                mod_name = rel[:-3].replace("/", ".")
                imports: list[str] = []
                for node in ast.walk(tree):
                    if isinstance(node, ast.Import):
                        for alias in node.names:
                            imports.append(alias.name.split(".")[0])
                    elif isinstance(node, ast.ImportFrom) and node.module:
                        imports.append(node.module.split(".")[0])
                for imp in sorted(set(imports))[:8]:
                    edge = (mod_name.split(".")[-1], imp)
                    if edge[0] != edge[1] and edge not in edge_set and len(edge_set) < 60:
                        edge_set.add(edge)
                        graph.module_edges.append(edge)

                for node in tree.body:
                    if isinstance(node, (ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef)):
                        if node.name.startswith("_") and not node.name == "__init__":
                            continue
                        code_counter += 1
                        s_ln = int(getattr(node, "lineno", 1))
                        e_ln = int(getattr(node, "end_lineno", min(len(lines), s_ln + 18)))
                        snippet = "\n".join(lines[s_ln - 1 : min(e_ln, s_ln + 24)])
                        doc = ast.get_docstring(node) or ""
                        ev_id = f"code:{Path(rel).stem}.{node.name}"
                        graph.code_anchors.append(
                            CodeAnchor(
                                evidence_id=ev_id,
                                file_path=rel,
                                symbol=node.name,
                                start_line=s_ln,
                                end_line=e_ln,
                                language="python",
                                snippet=snippet[:1200],
                                imports=sorted(set(imports))[:10],
                            )
                        )
                        if doc:
                            graph.items.append(
                                EvidenceItem(
                                    evidence_id=f"item:{ev_id}",
                                    kind="code",
                                    title=f"{rel}::{node.name}",
                                    summary=doc[:320],
                                    raw_text=snippet[:800],
                                    source_path=str(f),
                                    source_locator=f"{rel}:L{s_ln}-L{e_ln}",
                                )
                            )
                        if code_counter >= 40:
                            break

            elif ext in {".ts", ".tsx", ".js", ".jsx"} and code_counter < 40:
                try:
                    lines = f.read_text(encoding="utf-8", errors="ignore").splitlines()
                except OSError:
                    continue
                for idx, line in enumerate(lines, start=1):
                    m = _TS_SYMBOL_RE.match(line)
                    if m:
                        code_counter += 1
                        sym = m.group(1)
                        snippet = "\n".join(lines[idx - 1 : min(len(lines), idx + 18)])
                        graph.code_anchors.append(
                            CodeAnchor(
                                evidence_id=f"code:{Path(rel).stem}.{sym}",
                                file_path=rel,
                                symbol=sym,
                                start_line=idx,
                                end_line=min(len(lines), idx + 18),
                                language="typescript" if ext in {".ts", ".tsx"} else "javascript",
                                snippet=snippet[:1200],
                            )
                        )
                        if code_counter >= 40:
                            break

            elif ext == ".csv" and tab_counter < 20:
                try:
                    with f.open("r", encoding="utf-8-sig", errors="ignore", newline="") as fh:
                        reader = list(csv.reader(fh))
                    if len(reader) >= 2 and len(reader[0]) >= 2:
                        tab_counter += 1
                        graph.tables.append(
                            TableAsset(
                                evidence_id=f"tab:csv_{Path(rel).stem}",
                                label=f.name,
                                caption=f"Experimental data from {rel}",
                                headers=[c.strip() for c in reader[0][:10]],
                                rows=[[c.strip() for c in r[:10]] for r in reader[1:25]],
                                source_path=str(f),
                                source_locator=rel,
                            )
                        )
                except Exception:
                    continue

            elif ext == ".json" and f.stat().st_size <= 256 * 1024 and tab_counter < 20:
                try:
                    data = json.loads(f.read_text(encoding="utf-8"))
                except Exception:
                    continue
                # Detect flat metric dict or list-of-dicts experiment results
                if isinstance(data, dict) and data and all(isinstance(v, (int, float, str)) for v in data.values()):
                    tab_counter += 1
                    graph.tables.append(
                        TableAsset(
                            evidence_id=f"tab:metrics_{Path(rel).stem}",
                            label=f.name,
                            caption=f"Metrics from {rel}",
                            headers=["Metric", "Value"],
                            rows=[[str(k), str(v)] for k, v in list(data.items())[:20]],
                            source_path=str(f),
                            source_locator=rel,
                        )
                    )
                elif isinstance(data, list) and data and all(isinstance(r, dict) for r in data[:5]):
                    cols = list(data[0].keys())[:10]
                    tab_counter += 1
                    graph.tables.append(
                        TableAsset(
                            evidence_id=f"tab:json_{Path(rel).stem}",
                            label=f.name,
                            caption=f"Structured results from {rel}",
                            headers=[str(c) for c in cols],
                            rows=[[str(row.get(c, "")) for c in cols] for row in data[:20]],
                            source_path=str(f),
                            source_locator=rel,
                        )
                    )
