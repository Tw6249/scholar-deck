"""PyMuPDF PDF ingestor: sections, structured tables, embedded images + caption-guided vector figure crops."""
from __future__ import annotations

import re
from pathlib import Path

import pymupdf as fitz

from ..models import EvidenceGraph, EvidenceItem, FigureAsset, TableAsset

_NUM_RE = re.compile(r"(?<![A-Za-z_])[-+]?\d+(?:\.\d+)?%?(?![A-Za-z_])")
_HEADING_RE = re.compile(
    r"^(?:(\d+(?:\.\d+)?)\s+[A-Z\u4e00-\u9fff][^\n]{2,90}|(?:Abstract|Introduction|Related Work|Background|Method(?:ology)?|Experiments?|Results?|Ablation|Discussion|Conclusion|References|摘要|引言|相关工作|方法|实验|结论|参考文献))\s*$"
)
_FIG_CAPTION_RE = re.compile(r"^(?:Fig(?:ure|\.)?\s*(\d+(?:\.\d+)?)|图\s*(\d+(?:\.\d+)?))[\s:.：—-]", re.IGNORECASE)
_TAB_CAPTION_RE = re.compile(r"^(?:Table\s*(\d+(?:\.\d+)?)|Tab\.\s*(\d+(?:\.\d+)?)|表\s*(\d+(?:\.\d+)?))[\s:.：—-]", re.IGNORECASE)
_PDF_REF_PATTERNS: tuple[tuple[str, re.Pattern[str]], ...] = (
    ("fig", re.compile(r"(?m)^\s*(?:图\s*|Fig(?:ure|\.)?\s*)(\d+\.\d+)\s*([^\n]{0,90})")),
    ("tab", re.compile(r"(?m)^\s*(?:表\s*|Table\s*)(\d+\.\d+)\s*([^\n]{0,90})")),
    ("thm", re.compile(r"(?m)^\s*(?:定理\s*|Theorem\s*)(\d+\.\d+)\s*([^\n]{0,90})")),
    ("prop", re.compile(r"(?m)^\s*(?:命题\s*|Proposition\s*)(\d+\.\d+)\s*([^\n]{0,90})")),
    ("lem", re.compile(r"(?m)^\s*(?:引理\s*|Lemma\s*)(\d+\.\d+)\s*([^\n]{0,90})")),
    ("cor", re.compile(r"(?m)^\s*(?:推论\s*|Corollary\s*)(\d+\.\d+)\s*([^\n]{0,90})")),
    ("def", re.compile(r"(?m)^\s*(?:定义\s*|Definition\s*)(\d+\.\d+)\s*([^\n]{0,90})")),
    ("assump", re.compile(r"(?m)^\s*(?:假设\s*|Assumption\s*)(\d+\.\d+)\s*([^\n]{0,90})")),
    ("ex", re.compile(r"(?m)^\s*(?:例\s*|Example\s*)(\d+\.\d+)\s*([^\n]{0,90})")),
    ("eq", re.compile(r"(?m)(?:^|\s)\((\d+\.\d+)\)\s*$")),
)


def _extract_numbers(text: str) -> list[str]:
    seen: list[str] = []
    for m in _NUM_RE.findall(text):
        v = m.strip()
        if v and v not in seen:
            seen.append(v)
        if len(seen) >= 28:
            break
    return seen


def _looks_like_meaningful_image(w: int, h: int) -> bool:
    if w < 140 or h < 90:
        return False
    ratio = w / max(1, h)
    if ratio > 8.0 or ratio < 0.12:
        return False
    return True


class PdfIngestor:
    id = "pdf"

    def supports(self, path: Path) -> bool:
        return path.is_file() and path.suffix.lower() == ".pdf"

    def ingest(self, path: Path, assets_dir: Path, graph: EvidenceGraph) -> None:
        fig_dir = assets_dir / "source_figures"
        fig_dir.mkdir(parents=True, exist_ok=True)

        doc = fitz.open(str(path))
        try:
            meta = doc.metadata or {}
            if not graph.title and meta.get("title"):
                t = str(meta["title"]).strip()
                if len(t) >= 4 and not t.lower().endswith(".pdf"):
                    graph.title = t
            if not graph.authors and meta.get("author"):
                graph.authors = [a.strip() for a in re.split(r"[,;]", str(meta["author"])) if a.strip()][:8]

            all_pages_text: list[tuple[int, str]] = []
            fig_idx = len(graph.figures)
            tab_idx = len(graph.tables)

            for page_no in range(len(doc)):
                page = doc[page_no]
                text = page.get_text("text") or ""
                all_pages_text.append((page_no + 1, text))

                # 0. Populate ground-truth reference numbering catalog from PDF page text
                for ref_kind, ref_re in _PDF_REF_PATTERNS:
                    for rm in ref_re.finditer(text):
                        num = rm.group(1).strip()
                        title_snip = rm.group(2).strip()[:90] if rm.lastindex and rm.lastindex >= 2 else ""
                        # Skip TOC dotted leader lines (e.g. "图 6.1 ... 142") when already recorded or looks like TOC
                        if "...." in title_snip or "……" in title_snip:
                            continue
                        graph.ref_catalog.setdefault(
                            f"{ref_kind}:{num}",
                            {
                                "kind": ref_kind,
                                "number": num,
                                "label": f"{ref_kind}:{num}",
                                "title": title_snip,
                                "source": f"{path.name}#p{page_no + 1}",
                            },
                        )

                # Infer title & abstract from page 1 if missing
                if page_no == 0:
                    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
                    if not graph.title and lines:
                        # Prefer largest-font line on page 1
                        blocks = page.get_text("dict").get("blocks", [])
                        best_size = 0.0
                        best_title: list[str] = []
                        for blk in blocks:
                            for line in blk.get("lines", []):
                                for sp in line.get("spans", []):
                                    sz = float(sp.get("size", 0))
                                    stxt = str(sp.get("text", "")).strip()
                                    if len(stxt) < 3 or stxt.lower().startswith("arxiv:"):
                                        continue
                                    if sz > best_size + 0.5:
                                        best_size = sz
                                        best_title = [stxt]
                                    elif abs(sz - best_size) <= 0.6 and len(" ".join(best_title)) < 160:
                                        best_title.append(stxt)
                        if best_title:
                            graph.title = " ".join(best_title)[:200]
                    if not graph.abstract:
                        ab_m = re.search(
                            r"(?:Abstract|摘要)\s*\n(.*?)(?:\n\s*(?:1[\.\s]+Introduction|Keywords|Index Terms|引言|1\s+引言))",
                            text,
                            re.IGNORECASE | re.DOTALL,
                        )
                        if ab_m:
                            graph.abstract = re.sub(r"\s+", " ", ab_m.group(1)).strip()[:1500]

                # 1. Extract caption-guided figure crops (works for BOTH vector PDF drawings and bitmaps!)
                page_rect = page.rect
                text_blocks = page.get_text("blocks")  # (x0, y0, x1, y1, text, block_no, block_type)
                caption_rects: list[tuple[fitz.Rect, str]] = []
                for blk in text_blocks:
                    btxt = re.sub(r"\s+", " ", str(blk[4])).strip()
                    if _FIG_CAPTION_RE.match(btxt):
                        caption_rects.append((fitz.Rect(blk[0], blk[1], blk[2], blk[3]), btxt))

                for cap_rect, cap_text in caption_rects:
                    # Estimate figure region directly above caption up to the nearest preceding text block or top margin
                    col_left = 0.0 if cap_rect.x0 < page_rect.width * 0.45 else page_rect.width * 0.48
                    col_right = page_rect.width if cap_rect.x1 > page_rect.width * 0.55 else page_rect.width * 0.52
                    top_limit = page_rect.y0 + 32.0
                    for blk in text_blocks:
                        r = fitz.Rect(blk[0], blk[1], blk[2], blk[3])
                        if r.y1 <= cap_rect.y0 - 4 and r.x1 > col_left + 15 and r.x0 < col_right - 15:
                            btxt = str(blk[4]).strip()
                            # Ignore tiny figure axis labels; stop at multi-line prose paragraphs
                            if len(btxt) > 120 and not _FIG_CAPTION_RE.match(btxt):
                                top_limit = max(top_limit, r.y1 + 4)

                    crop_h = cap_rect.y0 - top_limit
                    if crop_h >= 75:
                        clip = fitz.Rect(
                            max(page_rect.x0 + 18, col_left + 10),
                            max(page_rect.y0 + 18, top_limit),
                            min(page_rect.x1 - 18, col_right - 10),
                            min(page_rect.y1 - 18, cap_rect.y0 - 2),
                        )
                        if clip.width >= 120 and clip.height >= 70:
                            fig_idx += 1
                            ev_id = f"fig:p{page_no + 1}_{fig_idx:02d}"
                            out_png = fig_dir / f"pdf_p{page_no + 1}_fig{fig_idx:02d}.png"
                            pix = page.get_pixmap(clip=clip, dpi=220, alpha=False)
                            pix.save(str(out_png))
                            graph.figures.append(
                                FigureAsset(
                                    evidence_id=ev_id,
                                    label=cap_text.split(":")[0][:32],
                                    caption=cap_text[:400],
                                    path=str(out_png),
                                    source_path=str(path),
                                    page_number=page_no + 1,
                                    width_px=pix.width,
                                    height_px=pix.height,
                                    aspect_ratio=round(pix.width / max(1, pix.height), 3),
                                    kind="pdf_crop",
                                )
                            )

                # 2. Fallback: embedded raster images if page had no caption crops
                if not caption_rects and fig_idx < 24:
                    for img_info in page.get_images(full=True)[:4]:
                        xref = img_info[0]
                        try:
                            base_img = doc.extract_image(xref)
                            w, h = int(base_img.get("width", 0)), int(base_img.get("height", 0))
                            if not _looks_like_meaningful_image(w, h):
                                continue
                            fig_idx += 1
                            ext = base_img.get("ext", "png")
                            out_path = fig_dir / f"pdf_p{page_no + 1}_img{fig_idx:02d}.{ext}"
                            out_path.write_bytes(base_img["image"])
                            graph.figures.append(
                                FigureAsset(
                                    evidence_id=f"fig:p{page_no + 1}_img{fig_idx:02d}",
                                    label=f"Page {page_no + 1} Image {fig_idx}",
                                    caption=f"Extracted image from page {page_no + 1}",
                                    path=str(out_path),
                                    source_path=str(path),
                                    page_number=page_no + 1,
                                    width_px=w,
                                    height_px=h,
                                    aspect_ratio=round(w / max(1, h), 3),
                                    kind="source_bitmap",
                                )
                            )
                        except Exception:
                            continue

                # 3. Extract structured tables via PyMuPDF find_tables()
                if tab_idx < 16:
                    try:
                        tf = page.find_tables()
                        tab_captions = [
                            re.sub(r"\s+", " ", str(b[4])).strip()
                            for b in text_blocks
                            if _TAB_CAPTION_RE.match(re.sub(r"\s+", " ", str(b[4])).strip())
                        ]
                        for t_i, tbl in enumerate(tf.tables[:3]):
                            data = tbl.extract() or []
                            cleaned_rows = [
                                [re.sub(r"\s+", " ", str(c or "")).strip() for c in row]
                                for row in data
                                if any(str(c or "").strip() for c in row)
                            ]
                            if len(cleaned_rows) < 2 or len(cleaned_rows[0]) < 2:
                                continue
                            tab_idx += 1
                            cap = tab_captions[t_i] if t_i < len(tab_captions) else f"Table on page {page_no + 1}"
                            graph.tables.append(
                                TableAsset(
                                    evidence_id=f"tab:p{page_no + 1}_{tab_idx:02d}",
                                    label=f"Table {tab_idx}",
                                    caption=cap[:300],
                                    headers=cleaned_rows[0][:10],
                                    rows=[r[:10] for r in cleaned_rows[1:16]],
                                    source_path=str(path),
                                    source_locator=f"page {page_no + 1}",
                                )
                            )
                    except Exception:
                        pass

            # 4. Segment document text into logical sections
            current_title = "Overview & Abstract"
            current_page = 1
            buf: list[str] = []
            sec_idx = len(graph.items)

            def _flush() -> None:
                nonlocal sec_idx
                joined = re.sub(r"\s+", " ", "\n".join(buf)).strip()
                if len(joined) < 60:
                    return
                sec_idx += 1
                graph.items.append(
                    EvidenceItem(
                        evidence_id=f"sec:{sec_idx:02d}",
                        kind="section",
                        title=current_title[:120],
                        summary=joined[:520],
                        raw_text=joined[:2600],
                        source_path=str(path),
                        source_locator=f"page {current_page}",
                        numbers=_extract_numbers(joined),
                    )
                )

            for pno, ptext in all_pages_text:
                for raw_line in ptext.splitlines():
                    line = raw_line.strip()
                    if not line:
                        continue
                    if _HEADING_RE.match(line) and len(line) <= 95:
                        _flush()
                        buf.clear()
                        current_title = line
                        current_page = pno
                    else:
                        buf.append(line)
            _flush()
        finally:
            doc.close()
