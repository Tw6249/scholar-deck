"""Unified multi-source ingestion pipeline (+ Markdown ingestor)."""
from __future__ import annotations

import re
from pathlib import Path
from typing import Sequence

from ..models import EvidenceGraph, EvidenceItem, TableAsset
from ..ports import SourceIngestor

_NUM_RE = re.compile(r"(?<![A-Za-z_])[-+]?\d+(?:\.\d+)?%?(?![A-Za-z_])")
_MD_HEADING_RE = re.compile(r"^(#{1,3})\s+(.+)$", re.MULTILINE)


class MarkdownIngestor:
    id = "markdown"

    def supports(self, path: Path) -> bool:
        return path.is_file() and path.suffix.lower() in {".md", ".markdown", ".txt"}

    def ingest(self, path: Path, assets_dir: Path, graph: EvidenceGraph) -> None:
        raw = path.read_text(encoding="utf-8", errors="ignore")
        matches = list(_MD_HEADING_RE.finditer(raw))
        if not matches:
            graph.items.append(
                EvidenceItem(
                    evidence_id=f"sec:{len(graph.items) + 1:02d}",
                    kind="section",
                    title=path.stem,
                    summary=raw[:500].strip(),
                    raw_text=raw[:2500].strip(),
                    source_path=str(path),
                    source_locator=path.name,
                    numbers=_NUM_RE.findall(raw)[:24],
                )
            )
            return

        if not graph.title and matches[0].group(1) == "#":
            graph.title = matches[0].group(2).strip()

        for idx, m in enumerate(matches):
            title = m.group(2).strip()
            start = m.end()
            end = matches[idx + 1].start() if idx + 1 < len(matches) else len(raw)
            body = raw[start:end].strip()
            if not body:
                continue
            graph.items.append(
                EvidenceItem(
                    evidence_id=f"sec:{len(graph.items) + 1:02d}",
                    kind="section",
                    title=title[:120],
                    summary=re.sub(r"\s+", " ", body)[:480],
                    raw_text=body[:2400],
                    source_path=str(path),
                    source_locator=f"{path.name}#{title}",
                    numbers=_NUM_RE.findall(body)[:24],
                )
            )

            # Parse pipe Markdown tables inside section
            lines = [ln.strip() for ln in body.splitlines() if ln.strip()]
            i = 0
            while i + 2 < len(lines):
                if "|" in lines[i] and re.match(r"^\|?[\s:-]+\|[\s|:-]+$", lines[i + 1]):
                    headers = [c.strip() for c in lines[i].strip("|").split("|")]
                    rows: list[list[str]] = []
                    j = i + 2
                    while j < len(lines) and "|" in lines[j]:
                        rows.append([c.strip() for c in lines[j].strip("|").split("|")])
                        j += 1
                    if headers and rows:
                        graph.tables.append(
                            TableAsset(
                                evidence_id=f"tab:md_{len(graph.tables) + 1:02d}",
                                label=title[:40],
                                caption=f"Table from {path.name} ({title})",
                                headers=headers[:10],
                                rows=[r[:10] for r in rows[:20]],
                                source_path=str(path),
                                source_locator=f"{path.name}#{title}",
                            )
                        )
                    i = j
                else:
                    i += 1


def ingest_sources(
    deck_id: str,
    source_paths: Sequence[str | Path],
    assets_dir: Path,
    ingestors: Sequence[SourceIngestor],
    *,
    title: str = "",
) -> EvidenceGraph:
    assets_dir.mkdir(parents=True, exist_ok=True)
    graph = EvidenceGraph(deck_id=deck_id, title=title)
    for raw in source_paths:
        p = Path(raw).expanduser().resolve()
        if not p.exists():
            continue
        graph.sources.append(str(p))
        for ing in ingestors:
            if ing.supports(p):
                ing.ingest(p, assets_dir, graph)
    if not graph.title and graph.sources:
        graph.title = Path(graph.sources[0]).stem.replace("_", " ").replace("-", " ").title()
    return graph
