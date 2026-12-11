"""Resilient Typst runtime wrapper: prefers Python `typst` wheel, falls back to system `typst` CLI."""
from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

try:
    import typst as _typst_mod  # type: ignore[import-untyped]
except ImportError:
    _typst_mod = None  # type: ignore[assignment]


def typst_backend() -> str:
    """Return active Typst backend: 'python-typst', 'cli', or 'unavailable'."""
    if _typst_mod is not None:
        return "python-typst"
    if shutil.which("typst"):
        return "cli"
    return "unavailable"


def typst_available() -> bool:
    return typst_backend() != "unavailable"


def compile_typst_file(typ_path: Path, *, root: Path | None = None) -> bytes:
    """Compile a `.typ` file into PDF bytes using python-typst or fallback system `typst` CLI."""
    typ_file = Path(typ_path).resolve()
    root_dir = Path(root).resolve() if root is not None else typ_file.parent

    if _typst_mod is not None:
        result: Any = _typst_mod.compile(str(typ_file), root=str(root_dir))
        if isinstance(result, (bytes, bytearray)):
            return bytes(result)
        raise RuntimeError(f"Unexpected typst.compile return type: {type(result).__name__}")

    cli = shutil.which("typst")
    if cli:
        with tempfile.TemporaryDirectory(prefix="scholar-deck-typst-") as td:
            out_pdf = Path(td) / "out.pdf"
            proc = subprocess.run(
                [cli, "compile", "--root", str(root_dir), str(typ_file), str(out_pdf)],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=120,
            )
            if proc.returncode != 0 or not out_pdf.is_file():
                err_msg = (proc.stderr or proc.stdout or "").strip()[-400:]
                raise RuntimeError(f"Typst CLI compile failed (exit {proc.returncode}): {err_msg}")
            return out_pdf.read_bytes()

    raise RuntimeError(
        "Typst compiler is unavailable on this architecture (neither Python package `typst` nor system `typst` CLI "
        "was found). PPTX and Markdown outputs still work; install the Typst CLI (https://typst.app) or "
        "`pip install typst` to enable PDF compilation."
    )
