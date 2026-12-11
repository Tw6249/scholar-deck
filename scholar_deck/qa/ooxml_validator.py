"""Strict OOXML structural & ISO/IEC 29500 XSD validator for compiled .pptx files.

Combines fast built-in checks (ZIP, Content_Types, rels, XML well-formedness,
placeholder leaks, chart axis/data-label traps, orphan timing targets, cross-slide
title drift & min-font floor) with full ISO/IEC 29500 XSD validation when the local
`pptx` skill validator is available.
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

import defusedxml.ElementTree as ET

from ..models import AuditIssue
from .pptx_surgery import run_iso_xsd_validation

_PLACEHOLDER_LEAK_RE = re.compile(
    r"\b(?:TODO|TBD|FIXME|lorem\s+ipsum|xxx{1,})\b|\[insert\s+|this\s+(?:page|slide)\s+layout",
    re.IGNORECASE,
)
_BARE_LATEX_LEAK_RE = re.compile(
    r"\\(?:mapsto|dagger|lambda|alpha|beta|gamma|delta|epsilon|rho|sigma|omega|nabla|partial|frac|hat|dot|bar|tilde|vec|sum|int|leq|geq|neq|approx|equiv|times|cdot|mathbb|mathcal|mathbf|mathrm|boldsymbol)\b"
    r"|\^\{?(?:dagger|ddagger)\}?"
    r"|\bmapsto\b",
)

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"


def inspect_pptx_layout_metrics(pptx_path: Path) -> dict[str, Any]:
    """Extracts cross-slide title y-positions, font sizes, and min body font telemetry from compiled .pptx."""
    p = Path(pptx_path)
    title_positions: list[tuple[int, float]] = []
    min_font_pt: float | None = None
    low_font_slides: list[tuple[int, float, str]] = []
    sections: list[str] = []

    if not p.is_file():
        return {"title_positions": [], "min_font_pt": None, "low_font_slides": [], "sections": []}

    try:
        with zipfile.ZipFile(p, "r") as zf:
            names = set(zf.namelist())
            if "ppt/presentation.xml" in names:
                pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
                for el in pres_root.iter():
                    if el.tag.endswith("}section") and el.attrib.get("name"):
                        sections.append(el.attrib["name"])

            slide_names = sorted(
                (n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)),
                key=lambda s: int(re.search(r"slide(\d+)\.xml$", s).group(1)),  # type: ignore[union-attr]
            )
            for sname in slide_names:
                s_num = int(re.search(r"slide(\d+)\.xml$", sname).group(1))  # type: ignore[union-attr]
                root = ET.fromstring(zf.read(sname))
                for sp in root.findall(f".//{{{P_NS}}}sp"):
                    cNvPr = sp.find(f".//{{{P_NS}}}cNvPr")
                    sp_name = cNvPr.attrib.get("name", "") if cNvPr is not None else ""
                    if sp_name == "SD_Title":
                        off = sp.find(f".//{{{A_NS}}}off")
                        if off is not None and "y" in off.attrib:
                            title_positions.append((s_num, round(int(off.attrib["y"]) / 914400.0, 3)))
                    # Inspect run font sizes (skip footer/nav/progress chrome)
                    if sp_name in {"SD_Nav", "SD_Footer", "SD_FooterRight", "SD_Footnote", "SD_Progress"}:
                        continue
                    for r in sp.findall(f".//{{{A_NS}}}r"):
                        rPr = r.find(f"{{{A_NS}}}rPr")
                        t_el = r.find(f"{{{A_NS}}}t")
                        txt = (t_el.text or "").strip() if t_el is not None else ""
                        if not txt or txt == "\u200b":
                            continue
                        if rPr is not None and "sz" in rPr.attrib:
                            sz_pt = int(rPr.attrib["sz"]) / 100.0
                            if min_font_pt is None or sz_pt < min_font_pt:
                                min_font_pt = sz_pt
                            if sz_pt < 9.5 and sp_name not in {"SD_EqTag", "SD_Caption", "SD_Meta"}:
                                low_font_slides.append((s_num, sz_pt, txt[:30]))
    except Exception:
        pass

    return {
        "title_positions": title_positions,
        "min_font_pt": min_font_pt,
        "low_font_slides": low_font_slides[:10],
        "sections": sections,
    }


def validate_pptx_file(
    pptx_path: Path,
    *,
    original_template: Path | None = None,
    run_xsd: bool = True,
) -> list[AuditIssue]:
    issues: list[AuditIssue] = []
    p = Path(pptx_path)
    if not p.is_file():
        return [
            AuditIssue(
                severity="error",
                code="OOXML_MISSING",
                owning_layer="ooxml",
                message=f"Compiled PPTX file does not exist: {p}",
                fix_hint="Re-run compile_presentation with target='pptx'.",
            )
        ]

    try:
        zf = zipfile.ZipFile(p, "r")
    except zipfile.BadZipFile as exc:
        return [
            AuditIssue(
                severity="error",
                code="OOXML_BAD_ZIP",
                owning_layer="ooxml",
                message=f"Corrupt ZIP container: {exc}",
                fix_hint="Rebuild PPTX from PresentationIR.",
            )
        ]

    with zf:
        names = set(zf.namelist())
        for req in ("[Content_Types].xml", "ppt/presentation.xml", "_rels/.rels"):
            if req not in names:
                issues.append(
                    AuditIssue(
                        severity="error",
                        code="OOXML_MISSING_PART",
                        owning_layer="ooxml",
                        message=f"Missing required OOXML part: {req}",
                    )
                )

        slide_names = sorted(
            (n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)),
            key=lambda s: int(re.search(r"slide(\d+)\.xml$", s).group(1)),  # type: ignore[union-attr]
        )
        if not slide_names:
            issues.append(
                AuditIssue(
                    severity="error",
                    code="OOXML_NO_SLIDES",
                    owning_layer="ooxml",
                    message="PPTX contains zero slides.",
                )
            )

        for name in sorted(names):
            if not (name.endswith(".xml") or name.endswith(".rels")):
                continue
            try:
                raw = zf.read(name)
                root = ET.fromstring(raw)
            except Exception as exc:
                issues.append(
                    AuditIssue(
                        severity="error",
                        code="OOXML_PARSE_ERROR",
                        owning_layer="ooxml",
                        message=f"Malformed XML in {name}: {exc}",
                    )
                )
                continue

            # Slide-level structural & content integrity checks
            if name in slide_names:
                slide_num = int(re.search(r"slide(\d+)\.xml$", name).group(1))  # type: ignore[union-attr]
                all_txt = " ".join((el.text or "") for el in root.iter() if el.tag.endswith("}t"))

                leak = _PLACEHOLDER_LEAK_RE.search(all_txt)
                if leak:
                    issues.append(
                        AuditIssue(
                            severity="error",
                            code="PLACEHOLDER_LEAK",
                            slide_index=slide_num,
                            owning_layer="ir",
                            message=f"Slide {slide_num} contains unfinished placeholder text '{leak.group(0)}'.",
                            fix_hint="Replace placeholder with real evidence-grounded content.",
                        )
                    )

                # Catch raw LaTeX command leaks rendered as plain text (<a:t> outside OMML <m:t>)
                plain_txt = " ".join((el.text or "") for el in root.iter(f"{{{A_NS}}}t"))
                latex_leak = _BARE_LATEX_LEAK_RE.search(plain_txt)
                if latex_leak:
                    issues.append(
                        AuditIssue(
                            severity="error",
                            code="OOXML_LATEX_LEAK",
                            slide_index=slide_num,
                            owning_layer="ooxml",
                            message=f"Slide {slide_num} contains unrendered LaTeX token '{latex_leak.group(0)}' in plain slide text.",
                            fix_hint="Wrap math expressions cleanly in $...$ and ensure Pandoc OMML conversion succeeds.",
                        )
                    )

                # Verify <p:timing> animation targets refer to existing shape IDs on this slide
                shape_ids = {
                    el.attrib["id"]
                    for el in root.findall(f".//{{{P_NS}}}cNvPr")
                    if "id" in el.attrib
                }
                for sp_tgt in root.findall(f".//{{{P_NS}}}timing//{{{P_NS}}}spTgt"):
                    spid = sp_tgt.attrib.get("spid")
                    if spid and spid not in shape_ids:
                        issues.append(
                            AuditIssue(
                                severity="error",
                                code="OOXML_ORPHAN_TIMING",
                                slide_index=slide_num,
                                owning_layer="ooxml",
                                message=f"Slide {slide_num} <p:timing> references missing shape id='{spid}' (triggers PowerPoint repair dialog).",
                                fix_hint="Remove stale <p:timing> targets or regenerate animations from current shape IDs.",
                            )
                        )

            # Native Chart XML traps (absorbed from Claude Code pptx skill)
            if name.startswith("ppt/charts/chart") and name.endswith(".xml"):
                declared_ax_ids = {
                    ax.find(f"{{{C_NS}}}axId").attrib.get("val")
                    for tag in ("catAx", "valAx", "dateAx", "serAx")
                    for ax in root.findall(f".//{{{C_NS}}}{tag}")
                    if ax.find(f"{{{C_NS}}}axId") is not None
                }
                for chart_tag in ("barChart", "lineChart", "areaChart", "scatterChart"):
                    for ch in root.findall(f".//{{{C_NS}}}{chart_tag}"):
                        grp = ch.find(f"{{{C_NS}}}grouping")
                        is_stacked = grp is not None and grp.attrib.get("val") in {"stacked", "percentStacked"}
                        if is_stacked:
                            for dl in ch.findall(f".//{{{C_NS}}}dLblPos"):
                                if dl.attrib.get("val") == "outEnd":
                                    issues.append(
                                        AuditIssue(
                                            severity="error",
                                            code="OOXML_CHART_STACKED_OUTEND",
                                            owning_layer="ooxml",
                                            message=f"{name} uses dLblPos='outEnd' on a stacked bar/column chart (PowerPoint treats file as corrupt).",
                                            fix_hint="Use 'ctr', 'inEnd', or 'inBase' for stacked chart data labels.",
                                        )
                                    )
                        for ref_ax in ch.findall(f"{{{C_NS}}}axId"):
                            val = ref_ax.attrib.get("val")
                            if val and declared_ax_ids and val not in declared_ax_ids:
                                issues.append(
                                    AuditIssue(
                                        severity="error",
                                        code="OOXML_CHART_UNDECLARED_AXIS",
                                        owning_layer="ooxml",
                                        message=f"{name} references undeclared axis id='{val}' (PowerPoint discards chart).",
                                        fix_hint="Ensure every chart series axis id matches a declared catAx/valAx.",
                                    )
                                )

            # Check internal relationship targets exist
            if name.endswith(".rels"):
                base_dir = Path(name).parent.parent
                for rel in root:
                    if rel.attrib.get("TargetMode") == "External":
                        continue
                    tgt = rel.attrib.get("Target", "")
                    if not tgt or tgt.startswith("http"):
                        continue
                    resolved = (base_dir / tgt).as_posix()
                    parts: list[str] = []
                    for seg in resolved.split("/"):
                        if seg == "..":
                            if parts:
                                parts.pop()
                        elif seg and seg != ".":
                            parts.append(seg)
                    norm = "/".join(parts)
                    if norm not in names:
                        issues.append(
                            AuditIssue(
                                severity="error",
                                code="OOXML_BROKEN_REL",
                                owning_layer="ooxml",
                                message=f"Broken relationship in {name} -> {tgt} (resolved {norm})",
                            )
                        )

    # Full ISO/IEC 29500 XSD validation via installed pptx skill validator (if present)
    if run_xsd and not any(i.code in {"OOXML_BAD_ZIP", "OOXML_PARSE_ERROR"} for i in issues):
        xsd_res = run_iso_xsd_validation(p, original_template=original_template)
        if xsd_res.get("available") and not xsd_res.get("ok"):
            for err_line in xsd_res.get("errors", [])[:12]:
                issues.append(
                    AuditIssue(
                        severity="error",
                        code="OOXML_ISO_XSD_FAIL",
                        owning_layer="ooxml",
                        message=f"ISO-29500 XSD validation failed: {err_line}",
                        fix_hint="Fix OOXML schema structure in compiler/generator so PowerPoint opens with zero repair warnings.",
                    )
                )

    return issues
