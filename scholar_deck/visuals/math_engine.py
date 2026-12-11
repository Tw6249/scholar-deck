"""Math formula engine: Batch LaTeX -> Native PowerPoint OMML (inline & display via single Pandoc call) + rich text parser."""
from __future__ import annotations

import hashlib
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from lxml import etree

from ..models import ThemeTokens, VisualAsset

OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# Matches inline $...$ (non-greedy, not starting/ending with space, avoiding currency like $100)
_INLINE_MATH_RE = re.compile(r"(?<!\\)\$(?!\s)([^$\n]+?)(?<!\s)\$")

_OMML_CACHE: dict[str, str | None] = {}


def _hex(c: str) -> str:
    s = c.strip().lstrip("#")
    return f"#{s}" if len(s) == 6 else "#111827"


def ensure_math_wrapped(text: str) -> str:
    """Auto-wraps bare LaTeX term keys (e.g. 'k_1 > k_2 \\lambda_2') in $...$ if no $ or CJK chars exist."""
    s = str(text or "").strip()
    if not s or "$" in s:
        return s
    has_cjk = any("\u4e00" <= ch <= "\u9fff" for ch in s)
    if not has_cjk and ("\\" in s or "_" in s or "^" in s):
        return f"${s}$"
    return s


def parse_rich_math_segments(text: str) -> list[tuple[str, str]]:
    """Splits text into alternating ('text', str) and ('math', latex) segments around $...$ delimiters."""
    s = str(text or "")
    if "$" not in s:
        return [("text", s)] if s else []
    segs: list[tuple[str, str]] = []
    last = 0
    for m in _INLINE_MATH_RE.finditer(s):
        if m.start() > last:
            segs.append(("text", s[last : m.start()]))
        expr = m.group(1).strip()
        if expr:
            segs.append(("math", expr))
        last = m.end()
    if last < len(s):
        segs.append(("text", s[last:]))
    return segs


def extract_all_inline_math(texts: list[str]) -> list[str]:
    """Collects all unique $...$ inline LaTeX expressions from a list of strings."""
    found: list[str] = []
    seen: set[str] = set()
    for t in texts:
        for kind, val in parse_rich_math_segments(t):
            if kind == "math" and val not in seen:
                seen.add(val)
                found.append(val)
    return found


def batch_latex_to_omml(expressions: list[str]) -> dict[str, str]:
    """Converts many LaTeX formulas to native PowerPoint OMML (<m:oMath>) in ONE fast Pandoc call with caching."""
    result: dict[str, str] = {}
    pending: list[str] = []
    for raw in expressions:
        key = raw.strip().strip("$").strip()
        if not key:
            continue
        if key in _OMML_CACHE:
            if _OMML_CACHE[key]:
                result[key] = _OMML_CACHE[key]  # type: ignore[assignment]
        elif key not in pending:
            pending.append(key)

    pandoc = shutil.which("pandoc")
    if not pending or not pandoc:
        return result

    # Build a single Markdown document with sentinel markers per formula
    md_blocks: list[str] = []
    for idx, expr in enumerate(pending):
        md_blocks.append(f"SDMARK_{idx}_START\n\n$$\n{expr}\n$$\n\nSDMARK_{idx}_END")
    md_doc = "\n\n".join(md_blocks) + "\n"

    with tempfile.TemporaryDirectory() as td:
        out_docx = Path(td) / "batch_eq.docx"
        try:
            proc = subprocess.run(
                [pandoc, "-f", "markdown", "-t", "docx", "-o", str(out_docx)],
                input=md_doc.encode("utf-8"),
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=20,
                check=False,
            )
            if proc.returncode != 0 or not out_docx.is_file():
                return result
            with zipfile.ZipFile(out_docx, "r") as zf:
                root = etree.fromstring(zf.read("word/document.xml"))
            body = root.find(f"{{{W_NS}}}body")
            if body is None:
                return result
            cur_idx: int | None = None
            for child in body:
                txt = "".join(child.itertext()).strip()
                m_start = re.match(r"^SDMARK_(\d+)_START$", txt)
                if m_start:
                    cur_idx = int(m_start.group(1))
                    continue
                if re.match(r"^SDMARK_(\d+)_END$", txt):
                    cur_idx = None
                    continue
                if cur_idx is not None and 0 <= cur_idx < len(pending):
                    omath = child.find(f".//{{{OMML_NS}}}oMath")
                    if omath is not None:
                        xml_str = etree.tostring(omath, encoding="unicode")
                        key = pending[cur_idx]
                        _OMML_CACHE[key] = xml_str
                        result[key] = xml_str
                        cur_idx = None
        except Exception:
            pass

    for expr in pending:
        if expr not in _OMML_CACHE:
            _OMML_CACHE[expr] = None
    return result


def latex_to_omml(latex: str) -> str | None:
    """Converts a single LaTeX equation to native Office MathML (<m:oMath>) using cached Pandoc pipeline."""
    key = latex.strip().strip("$").strip()
    if not key:
        return None
    mapped = batch_latex_to_omml([key])
    return mapped.get(key)


class MathFormulaGenerator:
    """Port 2 implementation: renders LaTeX into native OMML + crisp themed PNG/SVG fallback."""

    engine_id = "math"
    capabilities = {"math", "formula", "equation"}

    def render(self, spec: dict[str, Any], theme: ThemeTokens, out_dir: Path) -> VisualAsset:
        out_dir.mkdir(parents=True, exist_ok=True)
        latex = str(spec.get("latex") or "").strip()
        dpi = int(spec.get("dpi") or 260)
        font_size = float(spec.get("font_size") or 17.5)

        omml = latex_to_omml(latex)
        sig = hashlib.sha1(f"{latex}|{theme.bg}|{theme.fg}".encode("utf-8")).hexdigest()[:10]
        asset_id = str(spec.get("asset_id") or f"math_{sig}")
        png_path = out_dir / f"{asset_id}.png"
        svg_path = out_dir / f"{asset_id}.svg"

        plt.rcParams.update(
            {
                "mathtext.fontset": "stix",
                "font.sans-serif": [theme.body_font, "Source Han Sans CN", "Noto Sans SC", "DejaVu Sans"],
            }
        )
        fig = plt.figure(figsize=(6.4, 1.1), dpi=dpi)
        fig.patch.set_facecolor(_hex(theme.bg))
        display_eq = latex.strip("$")
        try:
            fig.text(0.5, 0.5, f"${display_eq}$", fontsize=font_size, ha="center", va="center", color=_hex(theme.fg))
            fig.savefig(png_path, dpi=dpi, bbox_inches="tight", pad_inches=0.14, facecolor=fig.get_facecolor())
            fig.savefig(svg_path, bbox_inches="tight", pad_inches=0.14, facecolor=fig.get_facecolor())
        except Exception:
            plt.close(fig)
            fig = plt.figure(figsize=(6.4, 1.1), dpi=dpi)
            fig.patch.set_facecolor(_hex(theme.bg))
            fig.text(0.5, 0.5, display_eq, fontsize=12.5, family="monospace", ha="center", va="center", color=_hex(theme.fg))
            fig.savefig(png_path, dpi=dpi, bbox_inches="tight", pad_inches=0.14, facecolor=fig.get_facecolor())
            fig.savefig(svg_path, bbox_inches="tight", pad_inches=0.14, facecolor=fig.get_facecolor())
        w_px = int(round(fig.get_figwidth() * dpi))
        h_px = int(round(fig.get_figheight() * dpi))
        plt.close(fig)

        return VisualAsset(
            asset_id=asset_id,
            engine=self.engine_id,
            png_path=str(png_path),
            svg_path=str(svg_path),
            omml_xml=omml,
            width_px=w_px,
            height_px=h_px,
            caption=str(spec.get("caption") or ""),
            metadata={"has_omml": bool(omml), "latex": latex},
        )
