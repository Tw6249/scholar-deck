"""LaTeX source (.tex + .bib + figures) ingestor with lossless formula, table, and vector figure extraction."""
from __future__ import annotations

import re
import shutil
from pathlib import Path

import pymupdf as fitz
from PIL import Image

from ..models import EvidenceGraph, EvidenceItem, FigureAsset, FormulaAsset, TableAsset

_NUM_RE = re.compile(r"(?<![A-Za-z_])[-+]?\d+(?:\.\d+)?%?(?![A-Za-z_])")
_SECTION_RE = re.compile(r"\\(chapter|section|subsection)\*?\{([^}]+)\}")
_EQUATION_RE = re.compile(
    r"\\begin\{(equation\*?|align\*?|gather\*?)\}(.*?)\\end\{\1\}",
    re.DOTALL,
)
_FIGURE_RE = re.compile(r"\\begin\{figure\*?\}(.*?)\\end\{figure\*?\}", re.DOTALL)
_TABLE_RE = re.compile(r"\\begin\{table\*?\}(.*?)\\end\{table\*?\}", re.DOTALL)
_THEOREM_ENV_RE = re.compile(
    r"\\begin\{(theorem|proposition|lemma|corollary|definition|assumption|example|remark)\}(?:\[([^\]]*)\])?(.*?)\\end\{\1\}",
    re.DOTALL,
)
_AUX_NEWLABEL_RE = re.compile(r"\\newlabel\{([^}]+)\}\{\{([^}]+)\}\{([^}]*)\}(.*)")
_AUX_HYPERREF_ANCHOR_RE = re.compile(
    r"\{(theorem|proposition|lemma|corollary|definition|assumption|example|remark|figure|table|equation)\.[^}]+\}"
)
_LOF_LOT_RE = re.compile(r"\\contentsline\s*\{(figure|table)\}\{\\numberline\s*\{([^}]+)\}\{\\ignorespaces\s*(.*?)\}\}\{([^}]*)\}")
_INCLUDEGRAPHICS_RE = re.compile(r"\\includegraphics(?:\[[^\]]*\])?\{([^}]+)\}")
_CAPTION_RE = re.compile(r"\\caption(?:\[[^\]]*\])?\{((?:[^{}]|\{[^{}]*\})+)\}", re.DOTALL)
_LABEL_RE = re.compile(r"\\label\{([^}]+)\}")
_BIB_ENTRY_RE = re.compile(r"@\w+\{([^,\s]+),(.*?)\n\}", re.DOTALL)

_ENV_KIND_MAP = {
    "theorem": "thm",
    "proposition": "prop",
    "lemma": "lem",
    "corollary": "cor",
    "definition": "def",
    "assumption": "assump",
    "example": "ex",
    "remark": "rem",
}

_LABEL_PREFIX_KIND = {
    "fig": "fig",
    "figure": "fig",
    "tab": "tab",
    "table": "tab",
    "thm": "thm",
    "theo": "thm",
    "theorem": "thm",
    "prop": "prop",
    "proposition": "prop",
    "lem": "lem",
    "lemma": "lem",
    "cor": "cor",
    "corollary": "cor",
    "def": "def",
    "defn": "def",
    "definition": "def",
    "assump": "assump",
    "asm": "assump",
    "assumption": "assump",
    "ex": "ex",
    "example": "ex",
    "eq": "eq",
    "eqn": "eq",
    "sec": "sec",
    "subsec": "sec",
    "ch": "sec",
    "chap": "sec",
}


def _infer_ref_kind_from_label(label: str) -> str | None:
    if ":" in label:
        pref = label.split(":", 1)[0].strip().lower()
        return _LABEL_PREFIX_KIND.get(pref)
    low = label.lower()
    for pref, kind in _LABEL_PREFIX_KIND.items():
        if low.startswith(pref + "_") or low.startswith(pref + "-"):
            return kind
    return None


def _parse_aux_catalog(search_roots: list[Path], graph: EvidenceGraph) -> dict[str, str]:
    """Reads LaTeX .aux files to extract exact ground-truth numbers for every \\label{...}."""
    label_to_num: dict[str, str] = {}
    seen_aux: set[Path] = set()
    for root in search_roots:
        if not root.is_dir():
            continue
        for aux_file in sorted(root.rglob("*.aux")):
            res = aux_file.resolve()
            if res in seen_aux:
                continue
            seen_aux.add(res)
            try:
                raw = aux_file.read_text(encoding="utf-8", errors="ignore")
            except OSError:
                continue
            for m in _AUX_NEWLABEL_RE.finditer(raw):
                lbl = m.group(1).strip()
                num = re.sub(r"\\[A-Za-z]+\{([^}]*)\}", r"\1", m.group(2)).strip()
                rest = m.group(4) or ""
                if not lbl or not num or lbl.startswith("tocindent"):
                    continue
                label_to_num[lbl] = num
                # Prefer LaTeX/hyperref ground-truth anchor kind (e.g. {theorem.3.3} even if label starts with lem:)
                kind: str | None = None
                am = _AUX_HYPERREF_ANCHOR_RE.search(rest)
                if am:
                    anchor_env = am.group(1).lower()
                    kind = _ENV_KIND_MAP.get(anchor_env) or _LABEL_PREFIX_KIND.get(anchor_env)
                if not kind:
                    kind = _infer_ref_kind_from_label(lbl)
                if kind and re.match(r"^[A-Z]?\d+(?:\.\d+)*$", num):
                    key = f"{kind}:{num}"
                    graph.ref_catalog.setdefault(
                        key,
                        {
                            "kind": kind,
                            "number": num,
                            "label": lbl,
                            "title": "",
                            "source": str(aux_file),
                        },
                    )
        # Also parse .lof / .lot for exact ground-truth figure & table numbers + full captions!
        for ext, kind in (("*.lof", "fig"), ("*.lot", "tab")):
            for list_file in sorted(root.rglob(ext)):
                try:
                    raw = list_file.read_text(encoding="utf-8", errors="ignore")
                except OSError:
                    continue
                for m in _LOF_LOT_RE.finditer(raw):
                    num = m.group(2).strip()
                    cap = _strip_tex(m.group(3))
                    if num:
                        key = f"{kind}:{num}"
                        existing = graph.ref_catalog.get(key)
                        if existing:
                            if cap and not existing.get("title"):
                                existing["title"] = cap[:140]
                        else:
                            graph.ref_catalog[key] = {
                                "kind": kind,
                                "number": num,
                                "label": key,
                                "title": cap[:140],
                                "source": str(list_file),
                            }
    return label_to_num


def _strip_tex(text: str) -> str:
    text = re.sub(r"(?<!\\)%.*", "", text)
    text = re.sub(r"\\textbf\{([^}]*)\}", r"\1", text)
    text = re.sub(r"\\emph\{([^}]*)\}", r"\1", text)
    text = re.sub(r"\\textit\{([^}]*)\}", r"\1", text)
    text = re.sub(r"\\cite[a-z]*\{([^}]*)\}", r"[\1]", text)
    text = re.sub(r"\\ref\{([^}]*)\}", r"\1", text)
    text = re.sub(r"\\[a-zA-Z]+\*?(?:\[[^\]]*\])?\{([^}]*)\}", r"\1", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def _extract_numbers(text: str) -> list[str]:
    seen: list[str] = []
    for m in _NUM_RE.findall(text):
        v = m.strip()
        if v and v not in seen:
            seen.append(v)
        if len(seen) >= 24:
            break
    return seen


def _resolve_figure_file(base_dir: Path, raw_ref: str) -> Path | None:
    ref = raw_ref.strip()
    cand = (base_dir / ref)
    if cand.is_file():
        return cand
    for ext in (".png", ".jpg", ".jpeg", ".pdf", ".svg", ".webp"):
        c = base_dir / (ref + ext)
        if c.is_file():
            return c
    # Fallback recursive search by filename stem
    stem = Path(ref).stem
    for p in base_dir.rglob(f"{stem}.*"):
        if p.suffix.lower() in {".png", ".jpg", ".jpeg", ".pdf", ".svg", ".webp"}:
            return p
    return None


def _parse_tabular(block: str) -> tuple[list[str], list[list[str]]]:
    m = re.search(r"\\begin\{tabular\*?\}.*?\n(.*?)\\end\{tabular\*?\}", block, re.DOTALL)
    if not m:
        return [], []
    body = m.group(1)
    body = re.sub(r"\\(toprule|midrule|bottomrule|hline|cline\{[^}]*\})", "", body)
    raw_rows = [r.strip() for r in body.split(r"\\") if r.strip()]
    parsed: list[list[str]] = []
    for row in raw_rows:
        if "&" not in row:
            continue
        cells = [_strip_tex(c) for c in row.split("&")]
        if any(cells):
            parsed.append(cells)
    if not parsed:
        return [], []
    return parsed[0], parsed[1:]


class LatexIngestor:
    id = "latex"

    def supports(self, path: Path) -> bool:
        if path.is_file() and path.suffix.lower() == ".tex":
            return True
        if path.is_dir():
            return any(path.glob("*.tex"))
        return False

    def ingest(self, path: Path, assets_dir: Path, graph: EvidenceGraph) -> None:
        tex_files = [path] if path.is_file() else sorted(path.rglob("*.tex"))
        base_dir = path.parent if path.is_file() else path
        fig_out_dir = assets_dir / "source_figures"
        fig_out_dir.mkdir(parents=True, exist_ok=True)

        # 0. Ground-truth reference numbering catalog from any .aux files (current dir + sibling build/main dir)
        aux_roots = [base_dir]
        if base_dir.parent.is_dir():
            for sib in base_dir.parent.iterdir():
                if sib.is_dir() and any(k in sib.name.lower() for k in ("整篇", "main", "build", "full", "thesis")):
                    aux_roots.append(sib)
        aux_label_nums = _parse_aux_catalog(aux_roots, graph)

        # 1. BibTeX citations
        for bib in base_dir.rglob("*.bib"):
            try:
                raw_bib = bib.read_text(encoding="utf-8", errors="ignore")
                for key, fields in _BIB_ENTRY_RE.findall(raw_bib):
                    t_m = re.search(r"title\s*=\s*[\{\"]([^\}\"]+)", fields, re.IGNORECASE)
                    a_m = re.search(r"author\s*=\s*[\{\"]([^\}\"]+)", fields, re.IGNORECASE)
                    y_m = re.search(r"year\s*=\s*[\{\"]?(\d{4})", fields, re.IGNORECASE)
                    author_short = a_m.group(1).split(" and ")[0].split(",")[0].strip() if a_m else key
                    year = y_m.group(1) if y_m else ""
                    title = t_m.group(1).strip() if t_m else key
                    graph.citations[key.strip()] = f"{author_short} ({year}): {title}"
            except OSError:
                continue

        # 2. Parse .tex files
        fig_counter = len(graph.figures)
        tab_counter = len(graph.tables)
        eq_counter = len(graph.formulas)
        sec_counter = len(graph.items)

        for tf in tex_files:
            try:
                raw = tf.read_text(encoding="utf-8", errors="ignore")
            except OSError:
                continue
            cleaned = re.sub(r"(?<!\\)%.*", "", raw)

            if not graph.title:
                tm = re.search(r"\\title(?:\[[^\]]*\])?\{((?:[^{}]|\{[^{}]*\})+)\}", cleaned, re.DOTALL)
                if tm:
                    graph.title = _strip_tex(tm.group(1))
            if not graph.authors:
                am = re.search(r"\\author\{((?:[^{}]|\{[^{}]*\})+)\}", cleaned, re.DOTALL)
                if am:
                    graph.authors = [a.strip() for a in re.split(r"\\and|,|\n", _strip_tex(am.group(1))) if a.strip()][:8]
            if not graph.abstract:
                ab = re.search(r"\\begin\{abstract\}(.*?)\\end\{abstract\}", cleaned, re.DOTALL)
                if ab:
                    graph.abstract = _strip_tex(ab.group(1))[:1500]

            # Sections
            matches = list(_SECTION_RE.finditer(cleaned))
            for idx, m in enumerate(matches):
                sec_counter += 1
                title = _strip_tex(m.group(2))
                start = m.end()
                end = matches[idx + 1].start() if idx + 1 < len(matches) else len(cleaned)
                body = _strip_tex(cleaned[start:end])
                graph.items.append(
                    EvidenceItem(
                        evidence_id=f"sec:{sec_counter:02d}",
                        kind="section",
                        title=title,
                        summary=body[:480],
                        raw_text=body[:2400],
                        source_path=str(tf),
                        source_locator=f"\\{m.group(1)}{{{title}}}",
                        numbers=_extract_numbers(body),
                    )
                )

            # Equations
            for m in _EQUATION_RE.finditer(cleaned):
                eq_counter += 1
                body = m.group(2).strip()
                lbl_m = _LABEL_RE.search(body)
                label = lbl_m.group(1) if lbl_m else f"eq_{eq_counter}"
                latex = _LABEL_RE.sub("", body).strip()
                graph.formulas.append(
                    FormulaAsset(
                        evidence_id=f"eq:{label}",
                        label=label,
                        latex=latex,
                        source_path=str(tf),
                        source_locator=f"equation:{label}",
                    )
                )
                if label in aux_label_nums:
                    num = aux_label_nums[label]
                    graph.ref_catalog[f"eq:{num}"] = {
                        "kind": "eq",
                        "number": num,
                        "label": label,
                        "title": latex[:80],
                        "source": str(tf),
                    }

            # Theorems / Propositions / Lemmas / Corollaries / Definitions / Assumptions / Examples
            for m in _THEOREM_ENV_RE.finditer(cleaned):
                env_name = m.group(1).lower()
                opt_title = _strip_tex(m.group(2) or "")
                body = m.group(3)
                lbl_m = _LABEL_RE.search(body)
                label = lbl_m.group(1).strip() if lbl_m else ""
                kind = _ENV_KIND_MAP.get(env_name, "thm")
                if label and label in aux_label_nums:
                    num = aux_label_nums[label]
                    graph.ref_catalog[f"{kind}:{num}"] = {
                        "kind": kind,
                        "number": num,
                        "label": label,
                        "title": opt_title or _strip_tex(body)[:90],
                        "source": str(tf),
                    }

            # Figures
            for m in _FIGURE_RE.finditer(cleaned):
                blk = m.group(1)
                cap_m = _CAPTION_RE.search(blk)
                lbl_m = _LABEL_RE.search(blk)
                caption = _strip_tex(cap_m.group(1)) if cap_m else ""
                base_lbl = lbl_m.group(1) if lbl_m else f"fig_{fig_counter + 1}"
                if base_lbl in aux_label_nums:
                    num = aux_label_nums[base_lbl]
                    graph.ref_catalog[f"fig:{num}"] = {
                        "kind": "fig",
                        "number": num,
                        "label": base_lbl,
                        "title": caption[:120],
                        "source": str(tf),
                    }
                for img_ref in _INCLUDEGRAPHICS_RE.findall(blk):
                    src_img = _resolve_figure_file(base_dir, img_ref)
                    if not src_img:
                        continue
                    fig_counter += 1
                    ev_id = f"fig:{base_lbl}" if fig_counter == 1 or base_lbl not in {f.label for f in graph.figures} else f"fig:{base_lbl}_{fig_counter}"
                    out_png = fig_out_dir / f"{re.sub(r'[^A-Za-z0-9_-]+', '_', ev_id)}.png"
                    w_px, h_px = 0, 0
                    if src_img.suffix.lower() == ".pdf":
                        doc = fitz.open(str(src_img))
                        if len(doc) > 0:
                            pix = doc[0].get_pixmap(dpi=240, alpha=False)
                            pix.save(str(out_png))
                            w_px, h_px = pix.width, pix.height
                        doc.close()
                        kind = "source_vector"
                    elif src_img.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp"}:
                        shutil.copy2(src_img, out_png if src_img.suffix.lower() == ".png" else out_png)
                        with Image.open(src_img) as im:
                            im.convert("RGBA").save(out_png)
                            w_px, h_px = im.size
                        kind = "source_bitmap"
                    else:
                        continue
                    graph.figures.append(
                        FigureAsset(
                            evidence_id=ev_id,
                            label=base_lbl,
                            caption=caption,
                            path=str(out_png),
                            source_path=str(src_img),
                            width_px=w_px,
                            height_px=h_px,
                            aspect_ratio=round(w_px / max(1, h_px), 3),
                            kind=kind,
                        )
                    )

            # Tables
            for m in _TABLE_RE.finditer(cleaned):
                blk = m.group(1)
                headers, rows = _parse_tabular(blk)
                if not headers and not rows:
                    continue
                tab_counter += 1
                cap_m = _CAPTION_RE.search(blk)
                lbl_m = _LABEL_RE.search(blk)
                label = lbl_m.group(1) if lbl_m else f"tab_{tab_counter}"
                caption = _strip_tex(cap_m.group(1)) if cap_m else ""
                if label in aux_label_nums:
                    num = aux_label_nums[label]
                    graph.ref_catalog[f"tab:{num}"] = {
                        "kind": "tab",
                        "number": num,
                        "label": label,
                        "title": caption[:120],
                        "source": str(tf),
                    }
                graph.tables.append(
                    TableAsset(
                        evidence_id=f"tab:{label}",
                        label=label,
                        caption=caption,
                        headers=headers,
                        rows=rows[:20],
                        source_path=str(tf),
                        source_locator=f"table:{label}",
                    )
                )
