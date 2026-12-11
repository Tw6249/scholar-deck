"""Slide-Native Figure Preparation Engine (Anti-PDF-Screenshot & Subpanel Reflow).

Replaces naive whole-page A4 print PDF screenshots with projection-grade slide visuals:
1. Direct 300-360 DPI rendering from vector PDFs with automatic whitespace border trimming.
2. Clean subpanel cropping (normalized [x0, y0, x1, y1] boxes) so dense 4-panel / 6-panel
   print figures are split into large, readable single/dual panels rather than shrunk to ants.
3. Horizontal widescreen reflow (`compose_horizontal_subpanels`) that aligns selected
   subpanels side-by-side at matched height for 16:9 slides.
4. Print-figure density & aspect-ratio diagnostics (`analyze_figure_slide_readiness`).
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Sequence

import pymupdf as fitz
from PIL import Image, ImageChops, ImageDraw, ImageFont

_SUBPANEL_TAG_RE = re.compile(r"\([a-h]\)")


def _hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    s = hex_color.strip().lstrip("#")
    if len(s) != 6:
        return (255, 255, 255)
    return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def autocrop_whitespace(im: Image.Image, *, tol: int = 12, pad_px: int = 12, bg_hex: str = "FFFFFF") -> Image.Image:
    """Trims uniform near-white/background borders cleanly and restores a crisp uniform padding."""
    rgb = im.convert("RGB")
    bg_col = _hex_to_rgb(bg_hex)
    bg_im = Image.new("RGB", rgb.size, bg_col)
    diff = ImageChops.difference(rgb, bg_im).convert("L")
    mask = diff.point(lambda p: 255 if p > tol else 0)
    bbox = mask.getbbox()
    if not bbox:
        return rgb
    x0, y0, x1, y1 = bbox
    cropped = rgb.crop((x0, y0, x1, y1))
    if pad_px <= 0:
        return cropped
    canvas = Image.new("RGB", (cropped.width + 2 * pad_px, cropped.height + 2 * pad_px), bg_col)
    canvas.paste(cropped, (pad_px, pad_px))
    return canvas


def render_pdf_vector_trimmed(
    src_path: Path | str,
    out_png: Path | str,
    *,
    page_index: int = 0,
    crop_box: Sequence[float] | None = None,
    dpi: int = 320,
    pad_px: int = 14,
    bg_hex: str = "FFFFFF",
    autocrop: bool = True,
) -> Path:
    """Renders a vector PDF (or raster image) cleanly at high DPI with optional normalized subpanel crop & whitespace trim."""
    src = Path(src_path).expanduser().resolve()
    dst = Path(out_png).expanduser().resolve()
    dst.parent.mkdir(parents=True, exist_ok=True)

    if src.suffix.lower() == ".pdf":
        doc = fitz.open(str(src))
        try:
            page = doc[max(0, min(page_index, len(doc) - 1))]
            rect = page.rect
            if crop_box and len(crop_box) == 4:
                x0, y0, x1, y1 = (float(v) for v in crop_box)
                clip = fitz.Rect(
                    rect.x0 + rect.width * max(0.0, min(1.0, x0)),
                    rect.y0 + rect.height * max(0.0, min(1.0, y0)),
                    rect.x0 + rect.width * max(0.0, min(1.0, x1)),
                    rect.y0 + rect.height * max(0.0, min(1.0, y1)),
                )
            else:
                clip = rect
            pix = page.get_pixmap(clip=clip, dpi=dpi, alpha=False)
            im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        finally:
            doc.close()
    else:
        with Image.open(src) as raw_im:
            im = raw_im.convert("RGB")
            if crop_box and len(crop_box) == 4:
                x0, y0, x1, y1 = (float(v) for v in crop_box)
                w, h = im.size
                im = im.crop((
                    int(round(w * max(0.0, min(1.0, x0)))),
                    int(round(h * max(0.0, min(1.0, y0)))),
                    int(round(w * max(0.0, min(1.0, x1)))),
                    int(round(h * max(0.0, min(1.0, y1)))),
                ))

    if autocrop:
        im = autocrop_whitespace(im, pad_px=pad_px, bg_hex=bg_hex)
    im.save(str(dst), "PNG", optimize=True)
    return dst


def compose_horizontal_subpanels(
    panel_specs: Sequence[dict[str, Any]],
    out_png: Path | str,
    *,
    gap_px: int = 36,
    pad_px: int = 18,
    bg_hex: str = "FFFFFF",
    target_height_px: int = 1080,
    dpi: int = 340,
    divider_hex: str | None = "CBD5E1",
) -> Path:
    """Extracts 2-3 subpanels from PDF/PNG sources and reflows them horizontally at uniform height for 16:9 projection.

    Each item in `panel_specs`:
      - path: str | Path (source .pdf or .png)
      - crop_box: optional [x0, y0, x1, y1] normalized coordinates
      - page_index: optional int (default 0)
      - autocrop: optional bool (default True)
      - weight: optional float height/width adjustment
    """
    rendered: list[Image.Image] = []
    bg_col = _hex_to_rgb(bg_hex)
    tmp_dir = Path(out_png).expanduser().resolve().parent / "_panel_tmp"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    try:
        for idx, spec in enumerate(panel_specs):
            tmp_p = tmp_dir / f"p_{idx}.png"
            render_pdf_vector_trimmed(
                spec["path"],
                tmp_p,
                page_index=int(spec.get("page_index", 0)),
                crop_box=spec.get("crop_box"),
                dpi=int(spec.get("dpi", dpi)),
                pad_px=int(spec.get("pad_px", 8)),
                bg_hex=bg_hex,
                autocrop=bool(spec.get("autocrop", True)),
            )
            with Image.open(tmp_p) as im:
                rendered.append(im.convert("RGB"))
    finally:
        for f in tmp_dir.glob("*.png"):
            try:
                f.unlink()
            except OSError:
                pass
        try:
            tmp_dir.rmdir()
        except OSError:
            pass

    if not rendered:
        raise ValueError("compose_horizontal_subpanels requires at least 1 panel.")

    # Scale each panel to uniform height (clamping extreme aspect ratios cleanly)
    h_ref = min(target_height_px, max(im.height for im in rendered))
    scaled: list[Image.Image] = []
    for im in rendered:
        scale = h_ref / max(1, im.height)
        new_w = max(1, int(round(im.width * scale)))
        scaled.append(im.resize((new_w, h_ref), Image.Resampling.LANCZOS))

    total_w = sum(im.width for im in scaled) + gap_px * (len(scaled) - 1) + 2 * pad_px
    total_h = h_ref + 2 * pad_px
    canvas = Image.new("RGB", (total_w, total_h), bg_col)
    draw = ImageDraw.Draw(canvas)
    div_col = _hex_to_rgb(divider_hex) if divider_hex else None

    cur_x = pad_px
    for idx, im in enumerate(scaled):
        if idx > 0 and div_col is not None:
            dx = cur_x - gap_px // 2
            draw.line([(dx, pad_px + 20), (dx, total_h - pad_px - 20)], fill=div_col, width=2)
        canvas.paste(im, (cur_x, pad_px))
        cur_x += im.width + gap_px

    dst = Path(out_png).expanduser().resolve()
    dst.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(str(dst), "PNG", optimize=True)
    return dst


def analyze_figure_slide_readiness(path: Path | str) -> dict[str, Any]:
    """Inspects an image or sibling source PDF for print multi-panel overcrowding risk."""
    p = Path(path)
    info: dict[str, Any] = {
        "exists": p.is_file(),
        "width_px": 0,
        "height_px": 0,
        "aspect_ratio": 1.5,
        "subpanel_tags": [],
        "min_pdf_font_pt": None,
        "print_multigrid_risk": False,
    }
    if not p.is_file():
        return info
    if p.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp", ".gif"}:
        try:
            with Image.open(p) as im:
                w, h = im.size
                info["width_px"] = w
                info["height_px"] = h
                info["aspect_ratio"] = round(w / max(1, h), 3)
        except Exception:
            pass
    pdf_cand = p if p.suffix.lower() == ".pdf" else p.with_suffix(".pdf")
    if pdf_cand.is_file():
        try:
            doc = fitz.open(str(pdf_cand))
            if len(doc) > 0:
                pg = doc[0]
                if not info["width_px"]:
                    info["aspect_ratio"] = round(pg.rect.width / max(1.0, pg.rect.height), 3)
                txt = pg.get_text("text") or ""
                tags = sorted(set(_SUBPANEL_TAG_RE.findall(txt)))
                info["subpanel_tags"] = tags
                sizes: list[float] = []
                for blk in pg.get_text("dict").get("blocks", []):
                    for ln in blk.get("lines", []):
                        for sp in ln.get("spans", []):
                            st = str(sp.get("text", "")).strip()
                            if len(st) >= 2:
                                sizes.append(float(sp.get("size", 0.0)))
                if sizes:
                    info["min_pdf_font_pt"] = round(min(sizes), 1)
                if len(tags) >= 4:
                    info["print_multigrid_risk"] = True
            doc.close()
        except Exception:
            pass
    return info
