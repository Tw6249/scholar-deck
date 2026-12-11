"""Source figure reuse & spotlight overlay annotator: lossless PDF/image crop + crisp callouts/arrows."""
from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Any

import pymupdf as fitz
import matplotlib

matplotlib.use("Agg")
import matplotlib.patches as mpatches
import matplotlib.pyplot as plt
from PIL import Image

from ..models import ThemeTokens, VisualAsset


def _hex(c: str) -> str:
    s = c.strip().lstrip("#")
    return f"#{s}" if len(s) == 6 else "#C2410C"


class FigureAnnotator:
    """Port 2 implementation: crops real paper figures and adds clean non-destructive callout highlights."""

    engine_id = "annotator"
    capabilities = {"annotation", "crop", "spotlight"}

    def render(self, spec: dict[str, Any], theme: ThemeTokens, out_dir: Path) -> VisualAsset:
        out_dir.mkdir(parents=True, exist_ok=True)
        src_path = Path(str(spec["source_path"])).expanduser().resolve()
        if not src_path.is_file():
            raise FileNotFoundError(f"Source figure/PDF not found: {src_path}")

        dpi = int(spec.get("dpi") or 240)
        crop = spec.get("crop_norm")  # optional [x0, y0, x1, y1] in 0..1

        if src_path.suffix.lower() == ".pdf":
            page_no = max(1, int(spec.get("page_number") or 1))
            doc = fitz.open(str(src_path))
            try:
                page = doc[min(page_no - 1, len(doc) - 1)]
                rect = page.rect
                if crop and len(crop) == 4:
                    clip = fitz.Rect(
                        rect.x0 + rect.width * float(crop[0]),
                        rect.y0 + rect.height * float(crop[1]),
                        rect.x0 + rect.width * float(crop[2]),
                        rect.y0 + rect.height * float(crop[3]),
                    )
                    pix = page.get_pixmap(clip=clip, dpi=dpi, alpha=False)
                else:
                    pix = page.get_pixmap(dpi=dpi, alpha=False)
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            finally:
                doc.close()
        else:
            img = Image.open(src_path).convert("RGB")
            if crop and len(crop) == 4:
                w, h = img.size
                img = img.crop(
                    (
                        int(w * float(crop[0])),
                        int(h * float(crop[1])),
                        int(w * float(crop[2])),
                        int(h * float(crop[3])),
                    )
                )

        annotations = spec.get("annotations") or []
        sig = hashlib.sha1(json.dumps(spec, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()[:10]
        asset_id = str(spec.get("asset_id") or f"annot_{src_path.stem}_{sig}")
        out_png = out_dir / f"{asset_id}.png"

        if not annotations:
            img.save(out_png)
            return VisualAsset(
                asset_id=asset_id,
                engine=self.engine_id,
                png_path=str(out_png),
                width_px=img.width,
                height_px=img.height,
                caption=str(spec.get("caption") or ""),
                metadata={"source_path": str(src_path), "annotated": False},
            )

        plt.rcParams.update({"font.sans-serif": [theme.body_font, "Microsoft YaHei", "DejaVu Sans"]})
        w_px, h_px = img.size
        fig, ax = plt.subplots(figsize=(w_px / 180.0, h_px / 180.0), dpi=180)
        ax.imshow(img)
        ax.axis("off")

        accent = _hex(theme.accent)
        primary = _hex(theme.primary)
        for ann in annotations:
            kind = str(ann.get("kind") or "box").lower()
            color = accent if ann.get("tone", "accent") == "accent" else primary
            if kind == "box" and "bbox" in ann:
                bx0, by0, bx1, by1 = [float(v) for v in ann["bbox"]]
                x, y, bw, bh = bx0 * w_px, by0 * h_px, (bx1 - bx0) * w_px, (by1 - by0) * h_px
                ax.add_patch(mpatches.Rectangle((x, y), bw, bh, fill=False, edgecolor=color, linewidth=2.6, zorder=4))
                if ann.get("label"):
                    ax.text(
                        x,
                        max(14, y - 6),
                        str(ann["label"]),
                        fontsize=10.5,
                        fontweight="bold",
                        color="#FFFFFF",
                        bbox={"facecolor": color, "edgecolor": "none", "pad": 2.4},
                        va="bottom",
                        ha="left",
                        zorder=5,
                    )
            elif kind == "arrow" and "from" in ann and "to" in ann:
                fx, fy = float(ann["from"][0]) * w_px, float(ann["from"][1]) * h_px
                tx, ty = float(ann["to"][0]) * w_px, float(ann["to"][1]) * h_px
                ax.annotate(
                    str(ann.get("label") or ""),
                    xy=(tx, ty),
                    xytext=(fx, fy),
                    fontsize=10.0,
                    fontweight="bold",
                    color="#FFFFFF",
                    bbox={"facecolor": color, "edgecolor": "none", "pad": 2.2} if ann.get("label") else None,
                    arrowprops={"arrowstyle": "-|>", "color": color, "lw": 2.5},
                    zorder=5,
                )

        plt.subplots_adjust(left=0, right=1, top=1, bottom=0)
        fig.savefig(out_png, dpi=180, bbox_inches="tight", pad_inches=0.04)
        plt.close(fig)

        with Image.open(out_png) as final_im:
            fw, fh = final_im.size
        return VisualAsset(
            asset_id=asset_id,
            engine=self.engine_id,
            png_path=str(out_png),
            width_px=fw,
            height_px=fh,
            caption=str(spec.get("caption") or ""),
            metadata={"source_path": str(src_path), "annotated": True, "annotation_count": len(annotations)},
        )
