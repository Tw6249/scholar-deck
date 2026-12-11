"""High-DPI slide snapshot renderer + numbered 3-column Contact Sheet generator for VLM & human visual QA."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import pymupdf as fitz
from PIL import Image, ImageDraw

from ..bridges.windows_bridge import WindowsPowerPointBridge


def _render_pdf_to_pngs(pdf_path: Path, out_dir: Path, dpi: int = 160) -> list[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(str(pdf_path))
    out: list[Path] = []
    try:
        for idx in range(len(doc)):
            pix = doc[idx].get_pixmap(dpi=dpi, alpha=False)
            p = out_dir / f"slide_{idx + 1:02d}.png"
            pix.save(str(p))
            out.append(p)
    finally:
        doc.close()
    return out


def build_contact_sheet(slide_pngs: list[Path], out_path: Path, cols: int = 3) -> Path | None:
    """Stitches per-slide PNGs into a numbered Contact Sheet grid for cross-slide consistency inspection."""
    valid = [p for p in slide_pngs if p.is_file()]
    if not valid:
        return None
    thumb_w = 560
    sample = Image.open(valid[0])
    aspect = sample.width / max(1, sample.height)
    sample.close()
    thumb_h = max(180, int(round(thumb_w / aspect)))
    pad = 22
    header_h = 26
    rows = (len(valid) + cols - 1) // cols

    sheet_w = pad + cols * (thumb_w + pad)
    sheet_h = pad + rows * (thumb_h + header_h + pad)
    canvas = Image.new("RGB", (sheet_w, sheet_h), (241, 245, 249))
    draw = ImageDraw.Draw(canvas)

    for idx, p in enumerate(valid):
        r, c = divmod(idx, cols)
        x = pad + c * (thumb_w + pad)
        y = pad + r * (thumb_h + header_h + pad)
        draw.rectangle([x - 1, y + header_h - 1, x + thumb_w + 1, y + header_h + thumb_h + 1], outline=(148, 163, 184), width=2)
        draw.text((x + 2, y + 4), f"SLIDE {idx + 1:02d}  ({p.name})", fill=(15, 23, 42))
        with Image.open(p) as im:
            resized = im.convert("RGB").resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
            canvas.paste(resized, (x, y + header_h))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out_path)
    return out_path


def render_deck_snapshots(
    artifact_path: Path,
    snapshots_dir: Path,
    *,
    bridge: WindowsPowerPointBridge | None = None,
    dpi: int = 160,
) -> dict[str, Any]:
    """Renders .pptx (via Windows PowerPoint COM / LibreOffice) or .pdf (via PyMuPDF) into slide PNGs + Contact Sheet."""
    p = Path(artifact_path).expanduser().resolve()
    if not p.is_file():
        return {"ok": False, "detail": f"Artifact not found: {p}", "slides": [], "contact_sheet": None}

    snapshots_dir.mkdir(parents=True, exist_ok=True)
    # Clear old slide PNGs in this target dir to prevent stale slide counts
    for old in snapshots_dir.glob("slide_*.png"):
        try:
            old.unlink()
        except OSError:
            pass

    ext = p.suffix.lower()
    if ext == ".pdf":
        slides = _render_pdf_to_pngs(p, snapshots_dir, dpi=dpi)
        driver = "pymupdf"
    elif ext == ".pptx":
        br = bridge or WindowsPowerPointBridge()
        slides = br.render_pptx_to_images(p, snapshots_dir, dpi=dpi)
        caps = br.capabilities()
        driver = "windows_powerpoint_com" if caps.get("com_ready") else ("libreoffice" if caps.get("libreoffice_path") else "unavailable")
    else:
        return {"ok": False, "detail": f"Unsupported snapshot format: {ext}", "slides": [], "contact_sheet": None}

    sheet = build_contact_sheet(slides, snapshots_dir / "contact_sheet.png") if slides else None
    return {
        "ok": len(slides) > 0,
        "driver": driver,
        "slide_count": len(slides),
        "slides": [str(s) for s in slides],
        "contact_sheet": str(sheet) if sheet else None,
    }
