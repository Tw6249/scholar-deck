"""Windows-first PowerPoint COM Bridge (subprocess-isolated true Office PDF/PNG export, real TextFrame2 overflow inspection, Morph transitions, live open/sync) with LibreOffice fallback."""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
from pathlib import Path
from typing import Any

import pymupdf as fitz

_COM_LOCK = threading.Lock()

_COM_WORKER_EXPORT_PDF = r"""
import sys, pythoncom, win32com.client
pptx_path, pdf_out = sys.argv[1], sys.argv[2]
pythoncom.CoInitialize()
app = None
pres = None
created = False
try:
    try:
        app = win32com.client.GetActiveObject("PowerPoint.Application")
    except Exception:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        created = True
    pres = app.Presentations.Open(pptx_path, ReadOnly=True, Untitled=False, WithWindow=False)
    pres.SaveAs(pdf_out, 32)
finally:
    if pres is not None:
        try: pres.Close()
        except Exception: pass
    del pres
    if created and app is not None:
        try: app.Quit()
        except Exception: pass
    del app
    pythoncom.CoUninitialize()
"""

_COM_WORKER_INSPECT_OVERFLOW = r"""
import json, sys, pythoncom, win32com.client
pptx_path = sys.argv[1]
pythoncom.CoInitialize()
app = None
pres = None
created = False
findings = []
try:
    try:
        app = win32com.client.GetActiveObject("PowerPoint.Application")
    except Exception:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        created = True
    pres = app.Presentations.Open(pptx_path, ReadOnly=True, Untitled=False, WithWindow=False)
    slide_h = float(pres.PageSetup.SlideHeight)
    slide_w = float(pres.PageSetup.SlideWidth)
    for s_idx in range(1, pres.Slides.Count + 1):
        slide = pres.Slides(s_idx)
        for sh_idx in range(1, slide.Shapes.Count + 1):
            shp = slide.Shapes(sh_idx)
            try:
                if not shp.HasTextFrame:
                    continue
                tf2 = shp.TextFrame2
                if not tf2.HasText:
                    continue
                txt = str(tf2.TextRange.Text or "").strip()
                if not txt:
                    continue
                bound_h = float(tf2.TextRange.BoundHeight)
                box_h = float(shp.Height)
                top = float(shp.Top)
                left = float(shp.Left)
                width = float(shp.Width)
                if bound_h > box_h + 6.0:
                    findings.append({
                        "slide_index": s_idx,
                        "shape_name": str(shp.Name),
                        "kind": "vertical_overflow",
                        "overflow_pt": round(bound_h - box_h, 1),
                        "preview": txt[:60],
                    })
                if top + bound_h > slide_h - 4.0 or left + width > slide_w + 4.0:
                    findings.append({
                        "slide_index": s_idx,
                        "shape_name": str(shp.Name),
                        "kind": "slide_boundary_clip",
                        "overflow_pt": round(max(top + bound_h - slide_h, left + width - slide_w), 1),
                        "preview": txt[:60],
                    })
            except Exception:
                continue
finally:
    if pres is not None:
        try: pres.Close()
        except Exception: pass
    del pres
    if created and app is not None:
        try: app.Quit()
        except Exception: pass
    del app
    pythoncom.CoUninitialize()
print(json.dumps(findings, ensure_ascii=False))
"""

_COM_WORKER_MORPH = r"""
import json, sys, pythoncom, win32com.client
pptx_path, duration = sys.argv[1], float(sys.argv[2])
pythoncom.CoInitialize()
app = None
pres = None
created = False
updated = 0
try:
    try:
        app = win32com.client.GetActiveObject("PowerPoint.Application")
    except Exception:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        created = True
    pres = app.Presentations.Open(pptx_path, ReadOnly=False, Untitled=False, WithWindow=False)
    for s_idx in range(2, pres.Slides.Count + 1):
        tr = pres.Slides(s_idx).SlideShowTransition
        tr.EntryEffect = 3954
        tr.Duration = duration
        updated += 1
    pres.Save()
finally:
    if pres is not None:
        try: pres.Close()
        except Exception: pass
    del pres
    if created and app is not None:
        try: app.Quit()
        except Exception: pass
    del app
    pythoncom.CoUninitialize()
print(json.dumps({"ok": True, "slides_updated": updated}))
"""


def _is_windows() -> bool:
    return sys.platform == "win32"


def _has_pywin32() -> bool:
    if not _is_windows():
        return False
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401

        return True
    except Exception:
        return False


def _has_powerpoint_installed() -> bool:
    if not _is_windows():
        return False
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application"):
            return True
    except Exception:
        return False


def _find_soffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    if _is_windows():
        for cand in (
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ):
            if Path(cand).is_file():
                return cand
    return None


class WindowsPowerPointBridge:
    """Port 6 implementation: Native Windows PowerPoint COM driver isolated in clean subprocesses with LibreOffice fallback."""

    bridge_id = "windows-powerpoint-com"

    def capabilities(self) -> dict[str, Any]:
        return {
            "platform": sys.platform,
            "pywin32": _has_pywin32(),
            "powerpoint_installed": _has_powerpoint_installed(),
            "com_ready": _has_pywin32() and _has_powerpoint_installed(),
            "libreoffice_path": _find_soffice(),
            "pandoc_path": shutil.which("pandoc"),
        }

    def _run_com_worker(self, script: str, args: list[str], timeout: int = 45) -> subprocess.CompletedProcess[str] | None:
        if not (_has_pywin32() and _has_powerpoint_installed()):
            return None
        with _COM_LOCK:
            try:
                return subprocess.run(
                    [sys.executable, "-c", script, *args],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    timeout=timeout,
                    check=False,
                )
            except Exception:
                return None

    def _export_pdf_via_com(self, pptx_path: Path, pdf_out: Path) -> bool:
        proc = self._run_com_worker(_COM_WORKER_EXPORT_PDF, [str(pptx_path.resolve()), str(pdf_out.resolve())])
        return bool(proc is not None and pdf_out.is_file() and pdf_out.stat().st_size > 0)

    def _export_pdf_via_soffice(self, pptx_path: Path, out_dir: Path) -> Path | None:
        soffice = _find_soffice()
        if not soffice:
            return None
        try:
            proc = subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=60,
                check=False,
            )
            pdf_out = out_dir / f"{pptx_path.stem}.pdf"
            if proc.returncode == 0 and pdf_out.is_file():
                return pdf_out
        except Exception:
            pass
        return None

    def render_pptx_to_images(self, pptx_path: Path, out_dir: Path, dpi: int = 160) -> list[Path]:
        """Exports .pptx to high-DPI per-slide PNGs using real Windows PowerPoint COM first, LibreOffice fallback."""
        out_dir.mkdir(parents=True, exist_ok=True)
        pptx_path = Path(pptx_path).expanduser().resolve()
        if not pptx_path.is_file():
            raise FileNotFoundError(f"PPTX not found: {pptx_path}")

        with tempfile.TemporaryDirectory() as td:
            pdf_path = Path(td) / f"{pptx_path.stem}.pdf"
            ok = self._export_pdf_via_com(pptx_path, pdf_path)
            if not ok:
                fb = self._export_pdf_via_soffice(pptx_path, Path(td))
                if fb is None:
                    return []
                pdf_path = fb

            doc = fitz.open(str(pdf_path))
            images: list[Path] = []
            try:
                for idx in range(len(doc)):
                    pix = doc[idx].get_pixmap(dpi=dpi, alpha=False)
                    img_out = out_dir / f"slide_{idx + 1:02d}.png"
                    pix.save(str(img_out))
                    images.append(img_out)
            finally:
                doc.close()
            return images

    def inspect_overflow(self, pptx_path: Path) -> list[dict[str, Any]]:
        """Uses Microsoft PowerPoint's real layout engine (TextFrame2.TextRange.BoundHeight) to catch true text overflow."""
        proc = self._run_com_worker(_COM_WORKER_INSPECT_OVERFLOW, [str(Path(pptx_path).expanduser().resolve())])
        if proc is None or not proc.stdout.strip():
            return []
        try:
            data = json.loads(proc.stdout.strip().splitlines()[-1])
            return data if isinstance(data, list) else []
        except Exception:
            return []

    def apply_morph_transitions(self, pptx_path: Path, duration_sec: float = 0.65) -> dict[str, Any]:
        """Injects native PowerPoint Morph transitions (ppEffectMorphByObject = 3954) on Windows."""
        proc = self._run_com_worker(_COM_WORKER_MORPH, [str(Path(pptx_path).expanduser().resolve()), str(duration_sec)])
        if proc is None or not proc.stdout.strip():
            return {"ok": False, "detail": "PowerPoint COM unavailable or failed on this host."}
        try:
            return json.loads(proc.stdout.strip().splitlines()[-1])
        except Exception as exc:
            return {"ok": False, "detail": str(exc)}

    def open_in_desktop_app(self, file_path: Path) -> dict[str, Any]:
        """Opens the compiled PPTX/PDF directly in Microsoft PowerPoint or OS default viewer on Windows."""
        target = Path(file_path).expanduser().resolve()
        if not target.is_file():
            return {"ok": False, "detail": f"File not found: {target}"}
        if _is_windows():
            try:
                os.startfile(str(target))  # type: ignore[attr-defined]
                return {"ok": True, "opened": str(target), "driver": "win32_startfile"}
            except Exception as exc:
                return {"ok": False, "detail": str(exc)}
        return {"ok": False, "detail": f"Direct desktop open unsupported on {sys.platform}"}

    def reveal_in_explorer(self, file_path: Path) -> dict[str, Any]:
        target = Path(file_path).expanduser().resolve()
        if not target.exists():
            return {"ok": False, "detail": f"Path not found: {target}"}
        if _is_windows():
            try:
                subprocess.Popen(["explorer", "/select,", str(target)])
                return {"ok": True, "path": str(target)}
            except Exception as exc:
                return {"ok": False, "detail": str(exc)}
        return {"ok": False, "detail": "Windows Explorer only available on win32"}
