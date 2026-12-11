"""Lossless OOXML inspection, ISO/IEC 29500 XSD validation bridge, and template surgery helpers.

Integrates cleanly with the installed Claude Code / Antigravity `pptx` skill scripts
(`scripts/office/validate.py`, `scripts/slide_text.py`, `scripts/add_slide.py`,
`scripts/clean.py`, `scripts/thumbnail.py`) when present, with pure-Python fallbacks
so ScholarDeck works reliably even in standalone environments.
"""
from __future__ import annotations

import os
import re
import subprocess
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation

_SYMBOL_FONT_RE = re.compile(r"Symbol|Wingdings( [23])?|Webdings", re.I)
_SYMBOL_GREEK = str.maketrans(
    "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ",
    "αβχδεφγηιϕκλμνοπθρστυϖωξψζΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ",
)
_PUA_MAP = {0xF000 + c: c for c in range(256) if chr(c).isprintable()}


def locate_pptx_skill_dir() -> Path | None:
    """Finds an installed `pptx` skill directory containing `scripts/office/validate.py`."""
    home = Path.home()
    candidates: list[Path] = []
    env_override = os.environ.get("SCHOLAR_DECK_PPTX_SKILL_DIR")
    if env_override:
        candidates.append(Path(env_override).expanduser())
    candidates.extend([
        home / ".gemini" / "config" / "skills" / "pptx",
        home / ".claude" / "skills" / "pptx",
        home / ".agents" / "skills" / "pptx",
    ])
    synced_root = home / ".claude" / "skills" / "synced"
    if synced_root.is_dir():
        for cand in sorted(synced_root.glob("*/pptx")):
            candidates.append(cand)
    for cand in candidates:
        if (cand / "scripts" / "office" / "validate.py").is_file():
            return cand.resolve()
    return None


def _run_skill_script(script_path: Path, args: list[str], *, timeout: int = 45) -> dict[str, Any]:
    env = dict(os.environ)
    env["PYTHONUTF8"] = "1"
    try:
        proc = subprocess.run(
            [sys.executable, str(script_path), *args],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            env=env,
            check=False,
        )
    except subprocess.TimeoutExpired:
        return {
            "ok": False,
            "returncode": -1,
            "stdout": "",
            "stderr": f"Script timed out after {timeout}s: {script_path.name}",
            "script": str(script_path),
        }
    return {
        "ok": proc.returncode == 0,
        "returncode": proc.returncode,
        "stdout": proc.stdout.strip(),
        "stderr": proc.stderr.strip(),
        "script": str(script_path),
    }


def run_iso_xsd_validation(
    pptx_path: Path | str,
    *,
    original_template: Path | str | None = None,
    verbose: bool = False,
) -> dict[str, Any]:
    """Runs full ISO/IEC 29500 XSD + PowerPoint-repair structural validation via `validate.py`."""
    p = Path(pptx_path).expanduser().resolve()
    skill_dir = locate_pptx_skill_dir()
    if skill_dir is None:
        return {
            "available": False,
            "ok": True,
            "errors": [],
            "message": "External ISO XSD validate.py not found; ran native OOXML validator only.",
        }
    validator_py = skill_dir / "scripts" / "office" / "validate.py"
    args = [str(p)]
    if original_template and Path(original_template).is_file():
        args.extend(["--original", str(Path(original_template).expanduser().resolve())])
    if verbose:
        args.append("--verbose")
    res = _run_skill_script(validator_py, args, timeout=60)
    combined = "\n".join(x for x in (res["stdout"], res["stderr"]) if x).strip()
    error_lines: list[str] = []
    if not res["ok"]:
        for ln in combined.splitlines():
            s = ln.strip()
            if not s or s.startswith("FAILED") or s.startswith("Validation "):
                continue
            error_lines.append(s)
        if not error_lines and combined:
            error_lines = [combined[:400]]
    return {
        "available": True,
        "ok": res["ok"],
        "returncode": res["returncode"],
        "errors": error_lines,
        "raw_output": combined,
        "validator_script": str(validator_py),
    }


def _fallback_extract_pptx_markdown(pptx_path: Path) -> str:
    prs = Presentation(str(pptx_path))
    blocks: list[str] = []
    for idx, slide in enumerate(prs.slides, start=1):
        lines = [f"<!-- Slide number: {idx} -->"]
        shapes = sorted(slide.shapes, key=lambda sh: (getattr(sh, "top", 0) or 0, getattr(sh, "left", 0) or 0))
        for shp in shapes:
            if shp.has_text_frame:
                for p in shp.text_frame.paragraphs:
                    parts: list[str] = []
                    for run in p.runs:
                        txt = run.text or ""
                        font_name = (run.font.name or "").strip()
                        if txt and _SYMBOL_FONT_RE.fullmatch(font_name):
                            txt = txt.translate(_PUA_MAP)
                            if font_name.lower() == "symbol":
                                txt = txt.translate(_SYMBOL_GREEK)
                        parts.append(txt)
                    line = "".join(parts).strip()
                    if not line:
                        # Also capture OMML math text (<m:t>) if present in paragraph XML
                        m_txt = "".join(el.text or "" for el in p._p.iter() if el.tag.endswith("}t"))
                        line = m_txt.strip()
                    if line:
                        lines.append(line)
            if shp.has_table:
                tbl = shp.table
                for r_i, row in enumerate(tbl.rows):
                    vals = [" ".join(c.text.split()).replace("|", "\\|") for c in row.cells]
                    lines.append("| " + " | ".join(vals) + " |")
                    if r_i == 0:
                        lines.append("|" + " --- |" * len(vals))
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                note = slide.notes_slide.notes_text_frame.text.strip()
                if note:
                    lines.append("")
                    lines.append("### Notes:")
                    lines.append(note)
        except Exception:
            pass
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks)


def extract_pptx_markdown(pptx_path: Path | str) -> str:
    """Extracts full readable slide text, tables, charts, and speaker notes as Markdown for Content QA."""
    p = Path(pptx_path).expanduser().resolve()
    skill_dir = locate_pptx_skill_dir()
    if skill_dir is not None:
        script = skill_dir / "scripts" / "slide_text.py"
        if script.is_file():
            res = _run_skill_script(script, [str(p)], timeout=30)
            if res["ok"] and res["stdout"]:
                return res["stdout"]
    return _fallback_extract_pptx_markdown(p)


def duplicate_template_slide(
    pptx_or_unpacked: Path | str,
    source_slide: str,
    *,
    after_slide: str | None = None,
    output_pptx: Path | str | None = None,
) -> dict[str, Any]:
    """Losslessly clones a slide (or slideLayout) with full OOXML rels & Content_Types registration."""
    skill_dir = locate_pptx_skill_dir()
    if skill_dir is None or not (skill_dir / "scripts" / "add_slide.py").is_file():
        return {"ok": False, "error": "add_slide.py not found in installed pptx skill directory."}
    args = [str(Path(pptx_or_unpacked).expanduser().resolve()), source_slide]
    if after_slide:
        args.extend(["--after", after_slide])
    if output_pptx:
        args.extend(["-o", str(Path(output_pptx).expanduser().resolve())])
    return _run_skill_script(skill_dir / "scripts" / "add_slide.py", args)


def clean_unpacked_pptx(unpacked_dir: Path | str) -> dict[str, Any]:
    """Removes orphaned slides, media, and relationship parts from an unpacked PPTX directory."""
    skill_dir = locate_pptx_skill_dir()
    if skill_dir is None or not (skill_dir / "scripts" / "clean.py").is_file():
        return {"ok": False, "error": "clean.py not found in installed pptx skill directory."}
    return _run_skill_script(skill_dir / "scripts" / "clean.py", [str(Path(unpacked_dir).expanduser().resolve())])
