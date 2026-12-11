"""Dual-Engine #1 (v0.2 Editorial Precision): Zero-Box Native Editable PPTX Compiler.

Key upgrades:
- Universal inline & display native PowerPoint OMML math (<a14:m>) via single batch Pandoc call;
- True bilingual editorial typography (<a:latin> Georgia/Segoe UI + <a:ea> Source Han Serif/Sans);
- Box-free academic editorial visual language (open hairline formulas, left-rule pull notes, Tufte hairline metrics, calm architectural covers/dividers);
- Persistent top narrative stepper + question_hook + transition_cue for effortless audience pacing;
- Content-aware spatial layout solver (aspect-ratio-aware wide visual top + bottom columns, optical vertical centering).
"""
from __future__ import annotations

import re
import shutil
import subprocess
import uuid
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from ..models import (
    BuildArtifact,
    ContentBlock,
    PresentationIR,
    PresentationUnit,
    ThemePack,
    ThemeTokens,
)
from ..visuals import FigureAnnotator, MathFormulaGenerator, MatplotlibChartGenerator, VectorDiagramGenerator
from ..visuals.math_engine import batch_latex_to_omml, ensure_math_wrapped, extract_all_inline_math, parse_rich_math_segments

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"

_VIDEO_EXTS = {".mp4", ".mov", ".webm", ".avi", ".mkv"}
_VIDEO_MIMES = {
    ".mp4": "video/mp4",
    ".mov": "video/quicktime",
    ".webm": "video/webm",
    ".avi": "video/x-msvideo",
    ".mkv": "video/x-matroska",
}


def _wrap_omml_mc(omml_inner: etree._Element, fallback_text: str, *, size_pt: float, color: str, bold: bool = False) -> etree._Element:
    """Wraps <a14:m> in ISO/IEC 29500-3 <mc:AlternateContent> so XSD validates cleanly while PowerPoint renders native OMML."""
    alt = etree.Element(f"{{{MC_NS}}}AlternateContent", nsmap={"mc": MC_NS})
    choice = etree.SubElement(alt, f"{{{MC_NS}}}Choice", nsmap={"a14": A14_NS}, Requires="a14")
    choice.append(omml_inner)
    fb = etree.SubElement(alt, f"{{{MC_NS}}}Fallback")
    r_el = etree.SubElement(fb, f"{{{A_NS}}}r")
    rPr = etree.SubElement(r_el, f"{{{A_NS}}}rPr", lang="en-US", sz=str(int(round(size_pt * 100))), i="1")
    if bold:
        rPr.set("b", "1")
    sf = etree.SubElement(rPr, f"{{{A_NS}}}solidFill")
    etree.SubElement(sf, f"{{{A_NS}}}srgbClr", val=color.strip().lstrip("#").upper())
    t_el = etree.SubElement(r_el, f"{{{A_NS}}}t")
    t_el.text = fallback_text or " "
    return alt


def _set_shape_name(shape: Any, name: str | None) -> Any:
    if name:
        try:
            shape.name = name
        except Exception:
            pass
    return shape


def _inject_presentation_sections(prs: Presentation, sections_spec: list[tuple[str, list[int]]]) -> None:
    """Writes PowerPoint-native collapsible slide sections (<p14:sectionLst>) into ppt/presentation.xml."""
    if not sections_spec:
        return
    pres_el = prs._element
    sld_id_els = pres_el.findall(f"{{{P_NS}}}sldIdLst/{{{P_NS}}}sldId")
    slide_ooxml_ids = [el.attrib.get("id") for el in sld_id_els]
    if not slide_ooxml_ids:
        return

    ext_lst = pres_el.find(f"{{{P_NS}}}extLst")
    if ext_lst is None:
        ext_lst = etree.SubElement(pres_el, f"{{{P_NS}}}extLst")

    sec_uri = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
    for old in list(ext_lst.findall(f"{{{P_NS}}}ext")):
        if old.attrib.get("uri") == sec_uri:
            ext_lst.remove(old)

    ext = etree.SubElement(ext_lst, f"{{{P_NS}}}ext", uri=sec_uri)
    sec_lst = etree.SubElement(ext, f"{{{P14_NS}}}sectionLst", nsmap={"p14": P14_NS})
    for sec_name, slide_indices in sections_spec:
        valid_ids = [slide_ooxml_ids[i] for i in slide_indices if 0 <= i < len(slide_ooxml_ids) and slide_ooxml_ids[i]]
        if not valid_ids:
            continue
        sec_el = etree.SubElement(
            sec_lst,
            f"{{{P14_NS}}}section",
            name=sec_name,
            id="{" + str(uuid.uuid4()).upper() + "}",
        )
        id_lst = etree.SubElement(sec_el, f"{{{P14_NS}}}sldIdLst")
        for sid in valid_ids:
            etree.SubElement(id_lst, f"{{{P14_NS}}}sldId", id=str(sid))


def _inject_fade_reveal_timing(slide: Any, shape_id_groups: list[list[int]], *, dur_ms: int = 260) -> None:
    """Appends ECMA-376 valid click-triggered Fade entrance animations (<p:timing>) for block groups."""
    groups = [[int(sid) for sid in grp if sid] for grp in shape_id_groups if grp]
    if not groups:
        return
    sld_el = slide._element
    for old in list(sld_el.findall(f"{{{P_NS}}}timing")):
        sld_el.remove(old)

    timing = etree.Element(f"{{{P_NS}}}timing")
    tn_lst = etree.SubElement(timing, f"{{{P_NS}}}tnLst")
    root_par = etree.SubElement(tn_lst, f"{{{P_NS}}}par")
    root_ctn = etree.SubElement(root_par, f"{{{P_NS}}}cTn", id="1", dur="indefinite", restart="never", nodeType="tmRoot")
    root_children = etree.SubElement(root_ctn, f"{{{P_NS}}}childTnLst")

    seq = etree.SubElement(root_children, f"{{{P_NS}}}seq", concurrent="1", nextAc="seek")
    seq_ctn = etree.SubElement(seq, f"{{{P_NS}}}cTn", id="2", dur="indefinite", nodeType="mainSeq")
    seq_children = etree.SubElement(seq_ctn, f"{{{P_NS}}}childTnLst")

    next_id = 3
    all_animated_sids: list[int] = []

    for grp in groups:
        step_par = etree.SubElement(seq_children, f"{{{P_NS}}}par")
        step_ctn = etree.SubElement(step_par, f"{{{P_NS}}}cTn", id=str(next_id), fill="hold")
        next_id += 1
        st = etree.SubElement(step_ctn, f"{{{P_NS}}}stCondLst")
        etree.SubElement(st, f"{{{P_NS}}}cond", delay="indefinite")
        step_ch = etree.SubElement(step_ctn, f"{{{P_NS}}}childTnLst")

        inner_par = etree.SubElement(step_ch, f"{{{P_NS}}}par")
        inner_ctn = etree.SubElement(inner_par, f"{{{P_NS}}}cTn", id=str(next_id), fill="hold")
        next_id += 1
        ist = etree.SubElement(inner_ctn, f"{{{P_NS}}}stCondLst")
        etree.SubElement(ist, f"{{{P_NS}}}cond", delay="0")
        inner_ch = etree.SubElement(inner_ctn, f"{{{P_NS}}}childTnLst")

        for s_idx, spid in enumerate(grp):
            all_animated_sids.append(spid)
            eff_par = etree.SubElement(inner_ch, f"{{{P_NS}}}par")
            eff_ctn = etree.SubElement(
                eff_par,
                f"{{{P_NS}}}cTn",
                id=str(next_id),
                presetID="10",
                presetClass="entr",
                presetSubtype="0",
                fill="hold",
                grpId="0",
                nodeType="clickEffect" if s_idx == 0 else "withEffect",
            )
            next_id += 1
            est = etree.SubElement(eff_ctn, f"{{{P_NS}}}stCondLst")
            etree.SubElement(est, f"{{{P_NS}}}cond", delay="0")
            eff_ch = etree.SubElement(eff_ctn, f"{{{P_NS}}}childTnLst")

            set_el = etree.SubElement(eff_ch, f"{{{P_NS}}}set")
            set_bhvr = etree.SubElement(set_el, f"{{{P_NS}}}cBhvr")
            set_ctn = etree.SubElement(set_bhvr, f"{{{P_NS}}}cTn", id=str(next_id), dur="1", fill="hold")
            next_id += 1
            sst = etree.SubElement(set_ctn, f"{{{P_NS}}}stCondLst")
            etree.SubElement(sst, f"{{{P_NS}}}cond", delay="0")
            tgt = etree.SubElement(set_bhvr, f"{{{P_NS}}}tgtEl")
            etree.SubElement(tgt, f"{{{P_NS}}}spTgt", spid=str(spid))
            anl = etree.SubElement(set_bhvr, f"{{{P_NS}}}attrNameLst")
            an = etree.SubElement(anl, f"{{{P_NS}}}attrName")
            an.text = "style.visibility"
            to_el = etree.SubElement(set_el, f"{{{P_NS}}}to")
            etree.SubElement(to_el, f"{{{P_NS}}}strVal", val="visible")

            anim = etree.SubElement(eff_ch, f"{{{P_NS}}}animEffect", transition="in", filter="fade")
            anim_bhvr = etree.SubElement(anim, f"{{{P_NS}}}cBhvr")
            etree.SubElement(anim_bhvr, f"{{{P_NS}}}cTn", id=str(next_id), dur=str(dur_ms))
            next_id += 1
            atgt = etree.SubElement(anim_bhvr, f"{{{P_NS}}}tgtEl")
            etree.SubElement(atgt, f"{{{P_NS}}}spTgt", spid=str(spid))

    prev_lst = etree.SubElement(seq, f"{{{P_NS}}}prevCondLst")
    pcond = etree.SubElement(prev_lst, f"{{{P_NS}}}cond", evt="onPrev", delay="0")
    etree.SubElement(etree.SubElement(pcond, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}sldTgt")

    next_lst = etree.SubElement(seq, f"{{{P_NS}}}nextCondLst")
    ncond = etree.SubElement(next_lst, f"{{{P_NS}}}cond", evt="onNext", delay="0")
    etree.SubElement(etree.SubElement(ncond, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}sldTgt")

    bld_lst = etree.SubElement(timing, f"{{{P_NS}}}bldLst")
    for spid in all_animated_sids:
        etree.SubElement(bld_lst, f"{{{P_NS}}}bldP", spid=str(spid), grpId="0", animBg="1")

    ext_lst = sld_el.find(f"{{{P_NS}}}extLst")
    if ext_lst is not None:
        sld_el.insert(list(sld_el).index(ext_lst), timing)
    else:
        sld_el.append(timing)


def _configure_video_timing(slide: Any, spid: int, *, autoplay: bool = True, loop: bool = True) -> None:
    """Configures canonical Office Open XML autoplay, seamless loop, and click-to-toggle-pause for an embedded video."""
    sld_el = slide._element
    timing = sld_el.find(f"{{{P_NS}}}timing")
    if timing is None:
        return
    # Update repeatCount on the existing <p:video> node matching spid
    target_vid_ctn = None
    max_id = 0
    for ctn in timing.iter(f"{{{P_NS}}}cTn"):
        try:
            max_id = max(max_id, int(ctn.attrib.get("id", "0")))
        except ValueError:
            pass
    for vid in timing.iter(f"{{{P_NS}}}video"):
        spt = vid.find(f".//{{{P_NS}}}spTgt")
        if spt is not None and spt.attrib.get("spid") == str(spid):
            target_vid_ctn = vid.find(f".//{{{P_NS}}}cTn")
            if target_vid_ctn is not None and loop:
                target_vid_ctn.set("repeatCount", "indefinite")
    root_child = timing.find(f".//{{{P_NS}}}cTn[@nodeType='tmRoot']/{{{P_NS}}}childTnLst")
    if root_child is None:
        return
    next_id = max_id + 1

    # Add click-on-video togglePause interactiveSeq so the presenter can click to pause/resume anytime
    iseq = etree.SubElement(root_child, f"{{{P_NS}}}seq", concurrent="1", nextAc="seek")
    ictn = etree.SubElement(
        iseq,
        f"{{{P_NS}}}cTn",
        id=str(next_id),
        restart="whenNotActive",
        fill="hold",
        evtFilter="cancelBubble",
        nodeType="interactiveSeq",
    )
    next_id += 1
    ist = etree.SubElement(ictn, f"{{{P_NS}}}stCondLst")
    icond = etree.SubElement(ist, f"{{{P_NS}}}cond", evt="onClick", delay="0")
    etree.SubElement(etree.SubElement(icond, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}spTgt", spid=str(spid))
    esync = etree.SubElement(ictn, f"{{{P_NS}}}endSync", evt="end", delay="0")
    etree.SubElement(esync, f"{{{P_NS}}}rtn", val="all")
    ich = etree.SubElement(ictn, f"{{{P_NS}}}childTnLst")
    p1 = etree.SubElement(ich, f"{{{P_NS}}}par")
    c1 = etree.SubElement(p1, f"{{{P_NS}}}cTn", id=str(next_id), fill="hold")
    next_id += 1
    etree.SubElement(etree.SubElement(c1, f"{{{P_NS}}}stCondLst"), f"{{{P_NS}}}cond", delay="0")
    p2 = etree.SubElement(etree.SubElement(c1, f"{{{P_NS}}}childTnLst"), f"{{{P_NS}}}par")
    c2 = etree.SubElement(p2, f"{{{P_NS}}}cTn", id=str(next_id), fill="hold")
    next_id += 1
    etree.SubElement(etree.SubElement(c2, f"{{{P_NS}}}stCondLst"), f"{{{P_NS}}}cond", delay="0")
    p3 = etree.SubElement(etree.SubElement(c2, f"{{{P_NS}}}childTnLst"), f"{{{P_NS}}}par")
    c3 = etree.SubElement(
        p3,
        f"{{{P_NS}}}cTn",
        id=str(next_id),
        presetID="2",
        presetClass="mediacall",
        presetSubtype="0",
        fill="hold",
        nodeType="clickEffect",
    )
    next_id += 1
    etree.SubElement(etree.SubElement(c3, f"{{{P_NS}}}stCondLst"), f"{{{P_NS}}}cond", delay="0")
    cmd = etree.SubElement(etree.SubElement(c3, f"{{{P_NS}}}childTnLst"), f"{{{P_NS}}}cmd", type="call", cmd="togglePause")
    bhvr = etree.SubElement(cmd, f"{{{P_NS}}}cBhvr")
    etree.SubElement(bhvr, f"{{{P_NS}}}cTn", id=str(next_id), dur="1", fill="hold")
    next_id += 1
    etree.SubElement(etree.SubElement(bhvr, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}spTgt", spid=str(spid))
    inext = etree.SubElement(iseq, f"{{{P_NS}}}nextCondLst")
    incond = etree.SubElement(inext, f"{{{P_NS}}}cond", evt="onClick", delay="0")
    etree.SubElement(etree.SubElement(incond, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}spTgt", spid=str(spid))

    if not autoplay:
        return

    # Ensure mainSeq exists and insert an automatic playFrom(0.0) withEffect on slide entry
    main_seq_ch = root_child.find(f"./{{{P_NS}}}seq/{{{P_NS}}}cTn[@nodeType='mainSeq']/{{{P_NS}}}childTnLst")
    if main_seq_ch is None:
        mseq = etree.Element(f"{{{P_NS}}}seq", concurrent="1", nextAc="seek")
        mctn = etree.SubElement(mseq, f"{{{P_NS}}}cTn", id=str(next_id), dur="indefinite", nodeType="mainSeq")
        next_id += 1
        main_seq_ch = etree.SubElement(mctn, f"{{{P_NS}}}childTnLst")
        pl = etree.SubElement(mseq, f"{{{P_NS}}}prevCondLst")
        pc = etree.SubElement(pl, f"{{{P_NS}}}cond", evt="onPrev", delay="0")
        etree.SubElement(etree.SubElement(pc, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}sldTgt")
        nl = etree.SubElement(mseq, f"{{{P_NS}}}nextCondLst")
        nc = etree.SubElement(nl, f"{{{P_NS}}}cond", evt="onNext", delay="0")
        etree.SubElement(etree.SubElement(nc, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}sldTgt")
        root_child.insert(0, mseq)

    ap1 = etree.SubElement(main_seq_ch, f"{{{P_NS}}}par")
    ac1 = etree.SubElement(ap1, f"{{{P_NS}}}cTn", id=str(next_id), fill="hold")
    next_id += 1
    etree.SubElement(etree.SubElement(ac1, f"{{{P_NS}}}stCondLst"), f"{{{P_NS}}}cond", delay="indefinite")
    ap2 = etree.SubElement(etree.SubElement(ac1, f"{{{P_NS}}}childTnLst"), f"{{{P_NS}}}par")
    ac2 = etree.SubElement(ap2, f"{{{P_NS}}}cTn", id=str(next_id), fill="hold")
    next_id += 1
    etree.SubElement(etree.SubElement(ac2, f"{{{P_NS}}}stCondLst"), f"{{{P_NS}}}cond", delay="0")
    ap3 = etree.SubElement(etree.SubElement(ac2, f"{{{P_NS}}}childTnLst"), f"{{{P_NS}}}par")
    ac3 = etree.SubElement(
        ap3,
        f"{{{P_NS}}}cTn",
        id=str(next_id),
        presetID="1",
        presetClass="mediacall",
        presetSubtype="0",
        fill="hold",
        nodeType="afterEffect",
    )
    next_id += 1
    etree.SubElement(etree.SubElement(ac3, f"{{{P_NS}}}stCondLst"), f"{{{P_NS}}}cond", delay="0")
    acmd = etree.SubElement(etree.SubElement(ac3, f"{{{P_NS}}}childTnLst"), f"{{{P_NS}}}cmd", type="call", cmd="playFrom(0.0)")
    abhvr = etree.SubElement(acmd, f"{{{P_NS}}}cBhvr")
    etree.SubElement(abhvr, f"{{{P_NS}}}cTn", id=str(next_id), dur="1", fill="hold")
    etree.SubElement(etree.SubElement(abhvr, f"{{{P_NS}}}tgtEl"), f"{{{P_NS}}}spTgt", spid=str(spid))


def _ensure_video_poster(video_path: Path, explicit_poster: Path | None, cache_dir: Path, tokens: ThemeTokens) -> Path:
    """Returns a PNG poster frame for embedded video (explicit poster -> ffmpeg frame -> crisp Pillow card)."""
    if explicit_poster and explicit_poster.is_file():
        return explicit_poster
    cache_dir.mkdir(parents=True, exist_ok=True)
    poster_out = cache_dir / f"{video_path.stem}_poster.png"
    if poster_out.is_file() and poster_out.stat().st_size > 0:
        return poster_out
    ffmpeg = shutil.which("ffmpeg")
    if ffmpeg:
        try:
            proc = subprocess.run(
                [ffmpeg, "-y", "-i", str(video_path), "-frames:v", "1", "-q:v", "2", str(poster_out)],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=15,
                check=False,
            )
            if proc.returncode == 0 and poster_out.is_file() and poster_out.stat().st_size > 0:
                return poster_out
        except Exception:
            pass
    w, h = 960, 540
    bg_hex = tokens.surface.lstrip("#")
    fg_hex = tokens.primary.lstrip("#")
    ac_hex = tokens.accent.lstrip("#")
    bg_rgb = tuple(int(bg_hex[i : i + 2], 16) for i in (0, 2, 4)) if len(bg_hex) == 6 else (244, 246, 251)
    fg_rgb = tuple(int(fg_hex[i : i + 2], 16) for i in (0, 2, 4)) if len(fg_hex) == 6 else (16, 32, 184)
    ac_rgb = tuple(int(ac_hex[i : i + 2], 16) for i in (0, 2, 4)) if len(ac_hex) == 6 else (194, 65, 12)
    im = Image.new("RGB", (w, h), bg_rgb)
    draw = ImageDraw.Draw(im)
    draw.rectangle([2, 2, w - 3, h - 3], outline=fg_rgb, width=4)
    cx, cy, r = w // 2, h // 2, 54
    draw.ellipse([cx - r, cy - r, cx + r, cy + r], fill=ac_rgb)
    draw.polygon([(cx - 16, cy - 24), (cx - 16, cy + 24), (cx + 26, cy)], fill=(255, 255, 255))
    im.save(str(poster_out), "PNG")
    return poster_out


def _rgb(hex_str: str) -> RGBColor:
    s = hex_str.strip().lstrip("#")
    if len(s) != 6:
        s = "111827"
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def _set_slide_bg(slide: Any, hex_color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(hex_color)


def _apply_theme_xml(prs: Presentation, tokens: ThemeTokens) -> None:
    """Writes ThemePack colors & bilingual fonts into ppt/theme/theme1.xml."""
    try:
        master = prs.slide_masters[0]
        theme_part = None
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                theme_part = rel.target_part
                break
        if theme_part is None:
            return
        root = etree.fromstring(theme_part.blob)
        clr_map = {
            "dk1": tokens.fg if not tokens.dark_mode else "111827",
            "lt1": tokens.bg if not tokens.dark_mode else "FFFFFF",
            "dk2": tokens.muted,
            "lt2": tokens.surface,
            "accent1": tokens.primary,
            "accent2": tokens.accent,
            "accent3": tokens.ok,
            "accent4": tokens.chart_palette[3] if len(tokens.chart_palette) > 3 else "5B4B8A",
            "accent5": tokens.chart_palette[4] if len(tokens.chart_palette) > 4 else "0E7490",
            "accent6": tokens.subtle,
            "hlink": tokens.primary,
            "folHlink": tokens.muted,
        }
        clr_scheme = root.find(f".//{{{A_NS}}}clrScheme")
        if clr_scheme is not None:
            clr_scheme.set("name", "ScholarDeckEditorial")
            for tag, val in clr_map.items():
                el = clr_scheme.find(f"{{{A_NS}}}{tag}")
                if el is not None:
                    for child in list(el):
                        el.remove(child)
                    srgb = etree.SubElement(el, f"{{{A_NS}}}srgbClr")
                    srgb.set("val", val.strip().lstrip("#").upper())
        font_scheme = root.find(f".//{{{A_NS}}}fontScheme")
        if font_scheme is not None:
            for tag, lat, ea in (
                ("majorFont", tokens.latin_heading_font, tokens.heading_font),
                ("minorFont", tokens.latin_body_font, tokens.body_font),
            ):
                f_el = font_scheme.find(f"{{{A_NS}}}{tag}/{{{A_NS}}}latin")
                if f_el is not None:
                    f_el.set("typeface", lat)
                ea_el = font_scheme.find(f"{{{A_NS}}}{tag}/{{{A_NS}}}ea")
                if ea_el is not None:
                    ea_el.set("typeface", ea)
        theme_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    except Exception:
        pass


def _set_run_font(
    run: Any,
    *,
    size_pt: float,
    color: str,
    ea_font: str,
    latin_font: str | None = None,
    bold: bool = False,
    italic: bool = False,
) -> None:
    """Sets true bilingual font pairing: <a:latin> for English/numbers + <a:ea> for CJK."""
    run.font.size = Pt(size_pt)
    run.font.color.rgb = _rgb(color)
    run.font.name = latin_font or ea_font
    run.font.bold = bold
    run.font.italic = italic
    rPr = run._r.get_or_add_rPr()
    if any(ord(ch) > 127 for ch in str(run.text or "")):
        rPr.set("lang", "zh-CN")
        rPr.set("altLang", "en-US")
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", ea_font)


def _style_omml_runs(omath_el: etree._Element, *, size_pt: float, color: str, bold: bool = False) -> None:
    """Applies OOXML-schema-ordered <a:rPr> (BEFORE <m:t>) so PowerPoint renders exact font size & color on OMML."""
    sz = str(int(round(size_pt * 100)))
    hex_val = color.strip().lstrip("#").upper()
    for r_el in omath_el.findall(f".//{{{M_NS}}}r"):
        # Remove any existing a:rPr to avoid duplicates
        for old in r_el.findall(f"{{{A_NS}}}rPr"):
            r_el.remove(old)
        a_rPr = etree.Element(f"{{{A_NS}}}rPr", sz=sz)
        if bold:
            a_rPr.set("b", "1")
        sf = etree.SubElement(a_rPr, f"{{{A_NS}}}solidFill")
        etree.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hex_val)
        # OOXML schema requires: m:rPr?, a:rPr?, m:t
        insert_idx = 1 if (len(r_el) > 0 and r_el[0].tag == f"{{{M_NS}}}rPr") else 0
        r_el.insert(insert_idx, a_rPr)


def _append_rich_runs(
    p: Any,
    text: str,
    omml_map: dict[str, str],
    *,
    size_pt: float,
    color: str,
    ea_font: str,
    latin_font: str | None = None,
    bold: bool = False,
    italic: bool = False,
    math_color: str | None = None,
) -> None:
    """Appends mixed plain text runs + native inline PowerPoint OMML (<a14:m>) runs into paragraph p."""
    # Enable ECMA-376 East Asian Kinsoku line-breaking so CJK punctuation (，。；）) never orphans at line start
    if any(ord(ch) > 127 for ch in str(text or "")):
        pPr = p._p.get_or_add_pPr()
        pPr.set("eaLnBrk", "1")
        pPr.set("hangingPunct", "1")
    segs = list(parse_rich_math_segments(text))
    # PowerPoint pads an inline equation on both sides; an ASCII space between it and a CJK character doubles the gap.
    def _cjk(ch: str) -> bool:
        return bool(ch) and ord(ch) >= 0x2E80
    for k, (kind, val) in enumerate(segs):
        if kind == "math" or not val:
            continue
        if k + 1 < len(segs) and segs[k + 1][0] == "math" and val.endswith(" ") and _cjk(val.rstrip(" ")[-1:]):
            val = val.rstrip(" ")
        if k > 0 and segs[k - 1][0] == "math" and val.startswith(" ") and _cjk(val.lstrip(" ")[:1]):
            val = val.lstrip(" ")
        segs[k] = (kind, val)
    for kind, val in segs:
        if kind == "math":
            omml_xml = omml_map.get(val)
            if omml_xml:
                try:
                    a14_m = etree.Element(f"{{{A14_NS}}}m", nsmap={"a14": A14_NS, "m": M_NS})
                    omath_el = etree.fromstring(omml_xml.encode("utf-8"))
                    _style_omml_runs(omath_el, size_pt=size_pt, color=math_color or color, bold=bold)
                    fb_txt = "".join(omath_el.itertext()).strip() or val
                    a14_m.append(omath_el)
                    p._p.append(_wrap_omml_mc(a14_m, fb_txt, size_pt=size_pt, color=math_color or color, bold=bold))
                    continue
                except Exception:
                    pass
            # Clean fallback if Pandoc unavailable
            r = p.add_run()
            r.text = val
            _set_run_font(r, size_pt=size_pt, color=math_color or color, ea_font=ea_font, latin_font="Cambria Math", bold=bold, italic=True)
        elif val:
            r = p.add_run()
            r.text = val
            _set_run_font(r, size_pt=size_pt, color=color, ea_font=ea_font, latin_font=latin_font, bold=bold, italic=italic)


def _add_rich_textbox(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    omml_map: dict[str, str],
    *,
    size_pt: float,
    color: str,
    ea_font: str,
    latin_font: str | None = None,
    bold: bool = False,
    italic: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    line_spacing: float = 1.22,
    math_color: str | None = None,
    name: str | None = None,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    _set_shape_name(tb, name)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
    tf.vertical_anchor = valign
    lines = str(text or "").split("\n")
    for idx, ln in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        _append_rich_runs(
            p,
            ln,
            omml_map,
            size_pt=size_pt,
            color=color,
            ea_font=ea_font,
            latin_font=latin_font,
            bold=bold,
            italic=italic,
            math_color=math_color,
        )
        # PowerPoint auto-centers any paragraph containing ONLY <a14:m> math runs;
        # append a zero-width space text run when left/right alignment is requested so it stays inline-aligned!
        if align != PP_ALIGN.CENTER:
            segs = parse_rich_math_segments(ln)
            if segs and all(k == "math" for k, _ in segs):
                r_zw = p.add_run()
                r_zw.text = "\u200b"
                _set_run_font(r_zw, size_pt=max(6.0, size_pt * 0.5), color=color, ea_font=ea_font, latin_font=latin_font)
    return tb


_PPR_BULLET_SUCCESSORS = ("tabLst", "defRPr", "extLst")


def _apply_hanging_bullet(p: Any, *, char: str | None, color: str, indent_in: float, size_pct: int = 100) -> None:
    """Native PowerPoint bullet with a hanging indent, so wrapped lines align with the text, not the marker.

    char=None indents the paragraph to the same text edge without a marker (continuation of the bullet above).
    """
    pPr = p._p.get_or_add_pPr()
    emu = int(round(indent_in * 914400))
    pPr.set("marL", str(emu))
    pPr.set("indent", str(-emu) if char else "0")
    for tag in ("buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx", "buFont", "buNone", "buAutoNum", "buChar", "buBlip"):
        for old in pPr.findall(qn(f"a:{tag}")):
            pPr.remove(old)
    if not char:
        bu_none = etree.Element(qn("a:buNone"))
        insert_at = len(pPr)
        for idx, child in enumerate(pPr):
            if etree.QName(child).localname in _PPR_BULLET_SUCCESSORS:
                insert_at = idx
                break
        pPr.insert(insert_at, bu_none)
        return
    bu_clr = etree.Element(qn("a:buClr"))
    etree.SubElement(bu_clr, qn("a:srgbClr"), val=color.strip().lstrip("#").upper())
    bu_sz = etree.Element(qn("a:buSzPct"), val=str(int(size_pct * 1000)))
    bu_font = etree.Element(qn("a:buFont"), typeface="Arial")
    bu_char = etree.Element(qn("a:buChar"), char=char)
    insert_at = len(pPr)
    for idx, child in enumerate(pPr):
        if etree.QName(child).localname in _PPR_BULLET_SUCCESSORS:
            insert_at = idx
            break
    for off, el in enumerate((bu_clr, bu_sz, bu_font, bu_char)):
        pPr.insert(insert_at + off, el)


def _add_rule(slide: Any, x: float, y: float, w: float, h: float, color: str, *, name: str | None = None) -> Any:
    """Adds a sleek borderless hairline or editorial vertical accent rule."""
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    _set_shape_name(shp, name)
    shp.fill.solid()
    shp.fill.fore_color.rgb = _rgb(color)
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def _add_soft_band(slide: Any, x: float, y: float, w: float, h: float, fill: str, *, name: str | None = None) -> Any:
    """Adds a borderless subtle editorial surface wash (NO AI box outline!)."""
    return _add_rule(slide, x, y, w, h, fill, name=name)


def _estimate_wrapped_lines(text: str, w_in: float, font_pt: float) -> int:
    """Accurately estimates wrapped visual lines honoring explicit newlines & CJK vs Latin widths after stripping LaTeX commands."""
    raw = str(text or "").strip()
    if not raw:
        return 0
    # Average glyph width in inches: CJK ~ font_pt/72, Latin/math ~ 0.56*font_pt/72
    cjk_w = font_pt / 72.0
    lat_w = (font_pt * 0.56) / 72.0
    eff_w = max(1.2, w_in)
    total_lines = 0
    for para in raw.split("\n"):
        clean = re.sub(r"\\(?:mathrm|mathbf|mathcal|mathbb|text|tilde|hat|bar|vec|dot)\{([^}]*)\}", r"\1", para)
        clean = re.sub(r"\\[A-Za-z]+", "x", clean)
        clean = re.sub(r"[\$\{\}\^_\\]", "", clean)
        para_w = sum(cjk_w if ord(ch) > 127 else lat_w for ch in clean)
        total_lines += max(1, int(para_w / eff_w) + 1)
    return total_lines


def _em_width(text: str) -> float:
    """Rough rendered width in em of text with inline $...$ math: CJK and full-width glyphs 1 em, the rest 0.55 em."""
    s = str(text or "")
    s = re.sub(r"\\(?:mathrm|mathbf|boldsymbol|text|tilde|hat|bar|vec)\{([^}]*)\}", r"\1", s)
    s = re.sub(r"\\[A-Za-z]+", "x", s)
    s = re.sub(r"[\$\{\}\^_\\]", "", s)
    return sum(1.0 if (ord(ch) > 0x2E7F or 0xFF00 <= ord(ch) <= 0xFFEF) else 0.55 for ch in s.strip())


def _visible_math_len(text: str) -> int:
    """Estimates visual glyph count of text containing inline $...$ LaTeX (e.g. '$\\lambda_2 \\ge 1.15$' -> ~7)."""
    s = str(text or "")
    s = re.sub(r"\\(?:mathrm|mathbf|text|tilde|hat|bar|vec)\{([^}]*)\}", r"\1", s)
    s = re.sub(r"\\[A-Za-z]+", "x", s)
    s = re.sub(r"[\$\{\}\^_\\]", "", s)
    return len(s.strip())


def _set_cell_borders(cell: Any, *, top: tuple[str, int] | None = None, bottom: tuple[str, int] | None = None) -> None:
    """Clean Booktabs academic horizontal-only rules in strict OOXML schema order (lnL, lnR, lnT, lnB BEFORE solidFill!)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for side in ("lnL", "lnR", "lnT", "lnB"):
        old = tcPr.find(qn(f"a:{side}"))
        if old is not None:
            tcPr.remove(old)
    border_els = []
    for side in ("lnL", "lnR"):
        ln = etree.Element(qn(f"a:{side}"), w="0", cap="flat", cmpd="sng", algn="ctr")
        etree.SubElement(ln, qn("a:noFill"))
        border_els.append(ln)
    for side, spec in (("lnT", top), ("lnB", bottom)):
        if spec is None:
            ln = etree.Element(qn(f"a:{side}"), w="0", cap="flat", cmpd="sng", algn="ctr")
            etree.SubElement(ln, qn("a:noFill"))
        else:
            col, width_emu = spec
            ln = etree.Element(qn(f"a:{side}"), w=str(width_emu), cap="flat", cmpd="sng", algn="ctr")
            sf = etree.SubElement(ln, qn("a:solidFill"))
            etree.SubElement(sf, qn("a:srgbClr"), val=col.strip().lstrip("#").upper())
            etree.SubElement(ln, qn("a:prstDash"), val="solid")
        border_els.append(ln)
    # Insert at index 0 in strict OOXML order so <a:solidFill> follows AFTER borders (prevents PowerPoint ignoring borders!)
    for idx, el in enumerate(border_els):
        tcPr.insert(idx, el)


def _image_aspect(img_path: Path) -> float:
    try:
        with Image.open(img_path) as im:
            return im.width / max(1, im.height)
    except Exception:
        return 1.6


def _add_fitted_picture(
    slide: Any, img_path: Path, x: float, y: float, max_w: float, max_h: float, *, valign: str = "middle"
) -> tuple[float, float, float, float]:
    """Fits picture inside box preserving aspect ratio; returns placed (cx, cy, w, h). valign: 'top' or 'middle'."""
    with Image.open(img_path) as im:
        iw, ih = im.size
    if iw <= 0 or ih <= 0:
        return (x, y, max_w, max_h)
    aspect = iw / ih
    box_aspect = max_w / max_h
    if aspect >= box_aspect:
        w = max_w
        h = w / aspect
    else:
        h = max_h
        w = h * aspect
    cx = x + (max_w - w) / 2.0
    cy = y if valign == "top" else y + (max_h - h) / 2.0
    slide.shapes.add_picture(str(img_path), Inches(cx), Inches(cy), width=Inches(w), height=Inches(h))
    return (cx, cy, w, h)


def _highlight_omml_color_terms(omath_el: etree._Element, latex_raw: str, accent_hex: str) -> None:
    """Paints matching OMML runs in accent color when source LaTeX contains \\color{red}{...}."""
    m = re.search(r"\\color\{red\}\{((?:[^{}]|\{[^{}]*\})+)\}", latex_raw)
    if not m:
        return
    inner = m.group(1)
    # Extract signature letters/symbols in order (e.g. e_L \boldsymbol{P}_\perp \boldsymbol{\zeta} -> ['e','L','P','⟂','ζ'])
    sym_map = {r"\zeta": "ζ", r"\perp": "⟂", r"\lambda": "λ", r"\mu": "μ", r"\varphi": "φ", r"\xi": "ξ"}
    norm = inner
    for k, v in sym_map.items():
        norm = norm.replace(k, v)
    norm = re.sub(r"\\[A-Za-z]+", "", norm)
    target = re.sub(r"[\s{}_^]", "", norm)
    if not target:
        return
    runs = omath_el.findall(f".//{{{M_NS}}}r")
    texts = ["".join(r.itertext()).strip() for r in runs]
    hex_val = accent_hex.strip().lstrip("#").upper()
    for i in range(len(runs)):
        acc = ""
        for j in range(i, len(runs)):
            acc += texts[j]
            if acc == target:
                for k in range(i, j + 1):
                    a_rPr = runs[k].find(f"{{{A_NS}}}rPr")
                    if a_rPr is not None:
                        a_rPr.set("b", "1")
                        for old_sf in a_rPr.findall(f"{{{A_NS}}}solidFill"):
                            a_rPr.remove(old_sf)
                        sf = etree.SubElement(a_rPr, f"{{{A_NS}}}solidFill")
                        etree.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hex_val)
                return
            if not target.startswith(acc):
                break


def _insert_display_omml(
    slide: Any,
    omml_xml: str,
    x: float,
    y: float,
    w: float,
    h: float,
    tokens: ThemeTokens,
    size_pt: float = 20.0,
    *,
    latex_raw: str = "",
) -> bool:
    """Inserts centered display-mode PowerPoint OMML equation wrapped in ISO-29500 <mc:AlternateContent>."""
    try:
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        _set_shape_name(tb, "SD_DisplayFormula")
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        a14_m = etree.Element(f"{{{A14_NS}}}m", nsmap={"a14": A14_NS, "m": M_NS})
        omath_para = etree.SubElement(a14_m, f"{{{M_NS}}}oMathPara")
        omath_el = etree.fromstring(omml_xml.encode("utf-8"))
        _style_omml_runs(omath_el, size_pt=size_pt, color=tokens.fg, bold=False)
        if latex_raw and r"\color{red}" in latex_raw:
            _highlight_omml_color_terms(omath_el, latex_raw, tokens.accent)
        fb_txt = "".join(omath_el.itertext()).strip()
        omath_para.append(omath_el)
        p._p.append(_wrap_omml_mc(a14_m, fb_txt, size_pt=size_pt, color=tokens.fg, bold=False))
        return True
    except Exception:
        return False


def _estimate_title_font_pt(assertion: str) -> float:
    plain = assertion.replace("$", "")
    eff_len = sum(1.75 if ord(ch) > 127 else 0.95 for ch in plain)
    if eff_len <= 42:
        return 22.5
    if eff_len <= 62:
        return 20.0
    if eff_len <= 84:
        return 18.0
    return 16.5


def _collect_all_deck_math(ir: PresentationIR) -> list[str]:
    """Gathers EVERY display & inline $...$ LaTeX string across the entire PresentationIR for 1-shot batch OMML conversion."""
    texts: list[str] = [ir.meta.title, ir.meta.subtitle, ir.narrative_arc.central_question, ir.narrative_arc.thesis_statement]
    display_exprs: list[str] = []
    for sec in ir.narrative_arc.sections:
        texts.append(sec.title)
    for u in ir.units:
        texts.extend([u.question_hook, u.assertion, u.subtitle, u.transition_cue])
        texts.extend(u.footnote_citations)
        for b in u.blocks:
            texts.extend([b.title, b.body, b.caption, b.env_label, b.proof_sketch, b.algo_inputs, b.algo_outputs])
            texts.extend(b.steps)
            if b.latex:
                display_exprs.append(b.latex.strip().strip("$").strip())
            for k, v in b.highlight_terms.items():
                texts.extend([ensure_math_wrapped(k), v])
            texts.extend(b.headers)
            for row in b.rows:
                texts.extend(row)
            for it in b.items:
                if isinstance(it, dict):
                    for key in ("claim", "title", "detail", "text", "value", "label", "delta"):
                        if it.get(key):
                            texts.append(str(it[key]))
                else:
                    texts.append(str(it))
    inline_exprs = extract_all_inline_math(texts)
    seen = set()
    merged: list[str] = []
    for e in display_exprs + inline_exprs:
        if e and e not in seen:
            seen.add(e)
            merged.append(e)
    return merged


class PptxNativeCompiler:
    """Port 3 implementation (v0.2 Editorial Precision): Zero-Box Native Editable PPTX with Universal Inline OMML."""

    target_id = "pptx"
    ir_min_version = "1.0"

    def __init__(self) -> None:
        self._chart_gen = MatplotlibChartGenerator()
        self._diagram_gen = VectorDiagramGenerator()
        self._math_gen = MathFormulaGenerator()
        self._annotator = FigureAnnotator()

    def _blank_layout(self, prs: Presentation) -> Any:
        for layout in prs.slide_layouts:
            if "blank" in (layout.name or "").lower() or len(layout.placeholders) == 0:
                return layout
        return prs.slide_layouts[-1]

    def _clear_template_slides(self, prs: Presentation) -> None:
        sldIdLst = prs.slides._sldIdLst
        for sldId in list(sldIdLst):
            rId = sldId.rId
            prs.part.drop_rel(rId)
            sldIdLst.remove(sldId)

    def _resolve_block_asset(self, block: ContentBlock, tokens: ThemeTokens, assets_dir: Path) -> Path | None:
        if block.type == "visual_ref" and block.asset_path:
            p = Path(block.asset_path)
            if not p.is_absolute():
                cand = assets_dir / block.asset_path
                if cand.is_file():
                    p = cand
            return p if p.is_file() else None
        if block.type == "chart_spec":
            asset = self._chart_gen.render(block.spec, tokens, assets_dir / "generated")
            return Path(asset.png_path)
        if block.type == "diagram_spec":
            asset = self._diagram_gen.render(block.spec, tokens, assets_dir / "generated")
            return Path(asset.png_path)
        return None

    def _add_native_chart(self, slide: Any, spec: dict[str, Any], x: float, y: float, w: float, h: float, tokens: ThemeTokens) -> bool:
        ctype = str(spec.get("chart_type") or "bar").lower()
        if ctype not in {"bar", "grouped_bar", "line"} or spec.get("annotations"):
            return False
        series = spec.get("series") or []
        if any(s.get("errors") or s.get("std") for s in series):
            return False
        cats = [str(c) for c in (spec.get("categories") or [])]
        if not cats:
            return False
        if not series and spec.get("values"):
            series = [{"name": str(spec.get("y_label") or "Value"), "values": spec["values"]}]
        if not series:
            return False

        chart_data = CategoryChartData()
        chart_data.categories = cats
        for s in series:
            chart_data.add_series(str(s.get("name") or "Series"), [float(v) for v in (s.get("values") or [])])

        xl_type = XL_CHART_TYPE.LINE_MARKERS if ctype == "line" else XL_CHART_TYPE.COLUMN_CLUSTERED
        graphic_frame = slide.shapes.add_chart(xl_type, Inches(x), Inches(y), Inches(w), Inches(h), chart_data)
        chart = graphic_frame.chart
        chart.has_legend = len(series) > 1
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.TOP
            chart.legend.include_in_layout = False
            chart.legend.font.size = Pt(10)
            chart.legend.font.name = tokens.body_font
            chart.legend.font.color.rgb = _rgb(tokens.muted)
        if spec.get("title"):
            chart.has_title = True
            chart.chart_title.text_frame.text = str(spec["title"])
            for p in chart.chart_title.text_frame.paragraphs:
                p.font.size = Pt(12)
                p.font.bold = True
                p.font.name = tokens.heading_font
                p.font.color.rgb = _rgb(tokens.fg)

        hi_set = set(str(s) for s in (spec.get("highlight_series") or []))
        for idx, ser in enumerate(chart.series):
            sname = str(series[idx].get("name") or "")
            is_hi = sname in hi_set or "ours" in sname.lower()
            col = tokens.accent if is_hi else tokens.chart_palette[idx % len(tokens.chart_palette)]
            if ctype == "line":
                ser.format.line.color.rgb = _rgb(col)
                ser.format.line.width = Pt(2.4 if is_hi else 1.7)
            else:
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = _rgb(col)
            ser.has_data_labels = len(cats) * len(series) <= 14
            if ser.has_data_labels:
                ser.data_labels.font.size = Pt(9.5)
                ser.data_labels.font.color.rgb = _rgb(tokens.fg)
        try:
            chart.value_axis.has_major_gridlines = True
            chart.value_axis.major_gridlines.format.line.color.rgb = _rgb(tokens.border)
            chart.value_axis.tick_labels.font.size = Pt(9.5)
            chart.value_axis.tick_labels.font.color.rgb = _rgb(tokens.muted)
            chart.category_axis.tick_labels.font.size = Pt(9.5)
            chart.category_axis.tick_labels.font.color.rgb = _rgb(tokens.muted)
            chart.category_axis.has_major_gridlines = False
        except Exception:
            pass
        return True

    def _draw_editorial_chrome(
        self,
        slide: Any,
        unit: PresentationUnit,
        ir: PresentationIR,
        tokens: ThemeTokens,
        omml_map: dict[str, str],
        slide_idx: int,
        total_slides: int,
        w_in: float,
        h_in: float,
    ) -> float:
        """Draws persistent narrative stepper, guiding question_hook (editorial only), Assertion/Title, and clean footer. Returns body y0."""
        margin_x = 0.60 if getattr(ir.meta, "chrome_style", "editorial") == "university_header" else 0.68
        inner_w = w_in - 2 * margin_x

        if getattr(ir.meta, "chrome_style", "editorial") == "university_header":
            # Chinese Engineering University Defense Header Bar (deep academic blue #003366, ~8.3% height)
            bar_h = 0.60
            _add_rule(slide, 0.0, 0.0, w_in, bar_h, tokens.primary, name="SD_HeaderBar")
            sections = ir.narrative_arc.sections[:6]
            sec_title_map = {sec.id: sec.title for sec in sections}
            inst = (ir.meta.header_institution or "中国地质大学（武汉）").strip()
            if unit.role == "backup":
                left_lbl = f"CUG  |  {inst} · Q&A 补充材料"
            else:
                cur_sec_name = sec_title_map.get(unit.section_id, "")
                left_lbl = f"CUG  |  {inst}" + (f" · {cur_sec_name}" if cur_sec_name else "")
            _add_rich_textbox(
                slide, margin_x, 0.13, 5.10, 0.34, left_lbl, omml_map,
                size_pt=12.0, color="FFFFFF", ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                bold=True, valign=MSO_ANCHOR.MIDDLE, name="SD_Nav",
            )
            # Right 6-segment minimalist progress navigation bar inside deep blue bar
            if sections:
                nav_x0 = 5.75
                nav_w = (w_in - margin_x) - nav_x0
                seg_w = nav_w / len(sections)
                for s_i, sec in enumerate(sections, start=1):
                    sx = nav_x0 + (s_i - 1) * seg_w
                    is_cur = (unit.role != "backup") and (sec.id == unit.section_id)
                    short_t = sec.title[:6]
                    _add_rich_textbox(
                        slide, sx, 0.13, seg_w - 0.04, 0.32, f"{s_i:02d} {short_t}", omml_map,
                        size_pt=10.5, color="FFFFFF" if is_cur else "BFD3EA",
                        ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                        bold=is_cur, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name="SD_Meta",
                    )
                    if is_cur:
                        _add_rule(slide, sx + 0.08, bar_h - 0.055, seg_w - 0.20, 0.045, "FFFFFF", name="SD_NavActive")

            # Crisp Title at exact y=0.77 in (ZERO orange question_hook!)
            title_pt = 20.5 if _visible_math_len(unit.assertion) <= 34 else 18.8
            _add_rich_textbox(
                slide, margin_x, 0.77, inner_w, 0.44, unit.assertion, omml_map,
                size_pt=title_pt, color=tokens.fg, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font,
                bold=True, line_spacing=1.12, math_color=tokens.primary, name="SD_Title",
            )
            _add_rule(slide, margin_x, 1.24, inner_w, 0.010, tokens.border, name="SD_TitleRule")
            _add_rule(slide, margin_x, 1.235, 0.90, 0.025, tokens.primary, name="SD_TitleAccent")

            # Takeaway line: the unit's subtitle, one sentence the audience should keep from this slide. Dark body
            # text behind a thin primary bar, one line at 15 pt when it fits, otherwise two lines at 14 pt.
            body_y0 = 1.40
            takeaway = (unit.subtitle or "").strip() if unit.role in {"main", "backup"} else ""
            if takeaway:
                one_line = _em_width(takeaway) <= 56.0
                tk_pt, tk_h, tk_y = (15.0, 0.34, 1.36) if one_line else (14.0, 0.60, 1.36)
                _add_rule(slide, margin_x, tk_y + 0.04, 0.045, tk_h - 0.07, tokens.primary, name="SD_TakeawayBar")
                _add_rich_textbox(
                    slide, margin_x + 0.17, tk_y, inner_w - 0.17, tk_h, takeaway, omml_map,
                    size_pt=tk_pt, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                    line_spacing=1.10, math_color=tokens.primary, name="SD_Takeaway",
                )
                body_y0 = tk_y + tk_h + 0.13

            # Minimal Academic Footer: thin hairline + left source citation + right slide number ONLY (ZERO transition_cue!)
            _add_rule(slide, margin_x, h_in - 0.46, inner_w, 0.008, tokens.border, name="SD_FooterRule")
            foot_y = h_in - 0.39
            if unit.footnote_citations:
                cite_txt = "  ·  ".join(unit.footnote_citations[:3])
                _add_rich_textbox(
                    slide, margin_x, foot_y, inner_w * 0.80, 0.28, cite_txt, omml_map,
                    size_pt=10.5, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                    italic=False, name="SD_Footnote",
                )
            main_total = sum(1 for u in ir.units if u.role != "backup")
            if unit.role == "backup":
                bak_idx = sum(1 for u in ir.units[:slide_idx] if u.role == "backup")
                page_txt = f"B{bak_idx}  |  {slide_idx:02d} / {total_slides:02d}"
            else:
                page_txt = f"{slide_idx:02d} / {main_total:02d}"
            _add_rich_textbox(
                slide, margin_x + inner_w * 0.80, foot_y, inner_w * 0.20, 0.28, page_txt, omml_map,
                size_pt=11.0, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                bold=True, align=PP_ALIGN.RIGHT, name="SD_FooterRight",
            )
            return body_y0

        # 1. Persistent Top Narrative Stepper (editorial mode)
        sections = ir.narrative_arc.sections
        tb_nav = slide.shapes.add_textbox(Inches(margin_x), Inches(0.24), Inches(inner_w), Inches(0.26))
        _set_shape_name(tb_nav, "SD_Nav")
        tf_nav = tb_nav.text_frame
        tf_nav.word_wrap = False
        tf_nav.margin_left = tf_nav.margin_right = tf_nav.margin_top = tf_nav.margin_bottom = Inches(0)
        p_nav = tf_nav.paragraphs[0]
        if unit.role == "backup":
            r_bak = p_nav.add_run()
            r_bak.text = "BACKUP · Q&A 补充推导"
            _set_run_font(r_bak, size_pt=9.5, color=tokens.accent, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=True)
        elif sections:
            nav_secs = sections[:6]
            nav_pt = 9.0 if len(nav_secs) >= 6 else 9.5
            nav_sep = "  ›  " if len(nav_secs) >= 6 else "   ›   "
            for s_i, sec in enumerate(nav_secs, start=1):
                is_cur = sec.id == unit.section_id
                if s_i > 1:
                    r_sep = p_nav.add_run()
                    r_sep.text = nav_sep
                    _set_run_font(r_sep, size_pt=nav_pt - 0.5, color=tokens.border, ea_font=tokens.body_font, latin_font=tokens.latin_body_font)
                r_s = p_nav.add_run()
                r_s.text = f"{s_i:02d} {sec.title}"
                _set_run_font(
                    r_s,
                    size_pt=nav_pt,
                    color=tokens.primary if is_cur else tokens.subtle,
                    ea_font=tokens.body_font,
                    latin_font=tokens.latin_body_font,
                    bold=is_cur,
                )
        else:
            r_t = p_nav.add_run()
            r_t.text = ir.meta.title[:56]
            _set_run_font(r_t, size_pt=9.5, color=tokens.subtle, ea_font=tokens.body_font, latin_font=tokens.latin_body_font)

        # 2. Guiding Question Hook (quiet editorial signpost: subtle terracotta square + crisp medium line)
        cur_y = 0.50
        if unit.question_hook:
            _add_rich_textbox(
                slide,
                margin_x,
                cur_y,
                inner_w,
                0.26,
                f"▪  {unit.question_hook}",
                omml_map,
                size_pt=10.6,
                color=tokens.accent if unit.role != "backup" else tokens.primary,
                ea_font=tokens.body_font,
                latin_font=tokens.latin_body_font,
                bold=False,
                line_spacing=1.08,
                name="SD_QuestionHook",
            )
            cur_y += 0.27

        # 3. Assertion Headline (Editorial Serif Display + Inline OMML; dynamic 1-line vs 2-line fit!)
        title_pt = _estimate_title_font_pt(unit.assertion)
        plain_eff = sum(1.75 if ord(ch) > 127 else 0.90 for ch in re.sub(r"\\[A-Za-z]+", "x", unit.assertion.replace("$", "")))
        est_lines = 1 if plain_eff <= 68 else 2
        title_h = 0.44 if est_lines == 1 else 0.78
        _add_rich_textbox(
            slide,
            margin_x,
            cur_y,
            inner_w,
            title_h,
            unit.assertion,
            omml_map,
            size_pt=title_pt,
            color=tokens.fg,
            ea_font=tokens.heading_font,
            latin_font=tokens.latin_heading_font,
            bold=True,
            line_spacing=1.14,
            math_color=tokens.primary,
            name="SD_Title",
        )
        rule_y = cur_y + title_h + 0.08
        _add_rule(slide, margin_x, rule_y, inner_w, 0.010, tokens.border, name="SD_TitleRule")

        # 4. Quiet Editorial Footer with delicate top colophon hairline
        _add_rule(slide, margin_x, h_in - 0.52, inner_w, 0.008, tokens.border, name="SD_FooterRule")
        foot_y = h_in - 0.42
        if unit.footnote_citations:
            cite_txt = "  ·  ".join(unit.footnote_citations[:3])
            _add_rich_textbox(
                slide,
                margin_x,
                foot_y,
                inner_w * 0.54,
                0.26,
                cite_txt,
                omml_map,
                size_pt=8.8,
                color=tokens.subtle,
                ea_font=tokens.body_font,
                latin_font=tokens.latin_body_font,
                italic=True,
                name="SD_Footnote",
            )
        right_foot = f"{unit.transition_cue}   |   {slide_idx:02d} / {total_slides:02d}" if unit.transition_cue else f"{slide_idx:02d} / {total_slides:02d}"
        _add_rich_textbox(
            slide,
            margin_x + inner_w * 0.52,
            foot_y,
            inner_w * 0.48,
            0.26,
            right_foot,
            omml_map,
            size_pt=9.0,
            color=tokens.muted if unit.transition_cue else tokens.subtle,
            ea_font=tokens.body_font,
            latin_font=tokens.latin_body_font,
            align=PP_ALIGN.RIGHT,
            name="SD_FooterRight",
        )

        # Ultra-delicate bottom reading progress track + active Oxford Navy fill
        frac = max(0.03, min(1.0, slide_idx / max(1, total_slides)))
        _add_rule(slide, 0.0, h_in - 0.032, w_in, 0.032, tokens.border, name="SD_ProgressTrack")
        _add_rule(slide, 0.0, h_in - 0.032, w_in * frac, 0.032, tokens.primary, name="SD_Progress")

        return rule_y + 0.20

    def _estimate_block_height(self, block: ContentBlock, w: float, assets_dir: Path, tokens: ThemeTokens) -> float:
        """Estimates natural editorial height (in inches) for optical vertical centering."""
        if block.type == "key_points":
            items = block.items[:6]
            body_pt = 15.0
            line_h = body_pt * 1.22 * 1.2 / 72.0
            tot = 0.0
            for it in items:
                txt = (str(it.get("claim", "")) + "：" + str(it.get("detail", ""))) if isinstance(it, dict) else str(it)
                tot += _estimate_wrapped_lines(txt, max(1.2, w - body_pt * 1.45 / 72.0), body_pt * 1.03) * line_h + 12 / 72.0
            return (0.38 if block.title else 0.0) + max(0.8, tot)
        if block.type == "table":
            return (0.36 if block.title else 0.0) + 0.44 + 0.42 * min(8, len(block.rows))
        if block.type == "theorem":
            stmt_lines = _estimate_wrapped_lines(block.body, w - 0.42, 14.3)
            stmt_paras = max(1, len(block.body.strip().split("\n"))) if block.body.strip() else 0
            eq_part = 0.96 if block.latex else 0.0
            proof_lines = _estimate_wrapped_lines(block.proof_sketch, w - 0.42, 13.3)
            return min(
                5.4,
                0.54
                + (stmt_lines * 0.285 + max(0, stmt_paras - 1) * 0.10 if stmt_lines else 0.0)
                + eq_part
                + (0.16 + proof_lines * 0.265 if proof_lines else 0.0)
                + 0.20,
            )
        if block.type == "algorithm":
            n_steps = min(14, len(block.steps))
            meta_h = (0.28 if block.algo_inputs else 0.0) + (0.28 if block.algo_outputs else 0.0)
            return min(4.9, 0.62 + meta_h + max(1, n_steps) * 0.34 + 0.16)
        if block.type == "formula":
            term_h = 0.0
            if block.highlight_terms:
                cols = 2 if (w >= 7.5 and len(block.highlight_terms) >= 2) else 1
                rows = (len(block.highlight_terms) + cols - 1) // cols
                term_h = 0.24 + rows * 0.62
            return 1.38 + term_h
        if block.type in {"callout", "quote"}:
            lines = max(2, _estimate_wrapped_lines(block.body, max(1.5, w - 0.22), 14.3))
            return max(0.86, (0.36 if block.title else 0.08) + lines * 0.30 + 0.12)
        if block.type == "metric_callouts":
            n = min(4, len(block.items))
            if w < 6.0:
                return max(1.2, n * 1.18)
            return 1.48
        if block.type == "code":
            n = min(20, len((block.code or "").splitlines()))
            return max(1.6, 0.42 + n * 0.22)
        if block.type in {"visual_ref", "chart_spec", "diagram_spec"}:
            p = self._resolve_block_asset(block, tokens, assets_dir)
            if p and p.is_file():
                ar = _image_aspect(p)
                return min(4.6, w / max(0.6, ar) + (0.32 if block.caption else 0.0))
        return 3.0

    def _render_block(
        self,
        slide: Any,
        block: ContentBlock,
        x: float,
        y: float,
        w: float,
        h: float,
        tokens: ThemeTokens,
        omml_map: dict[str, str],
        assets_dir: Path,
        *,
        horizontal_points: bool = False,
        univ_mode: bool = False,
        img_valign: str = "middle",
    ) -> None:
        if block.type == "key_points":
            items = block.items[:6]
            if horizontal_points and len(items) >= 2 and w >= 7.5:
                # Editorial horizontal multi-column takeaways separated ONLY by ultra-fine vertical hairlines!
                n_cols = min(4, len(items))
                gap = 0.30 if n_cols >= 4 else 0.42
                col_w = (w - gap * (n_cols - 1)) / n_cols
                lead_pt = 14.0 if n_cols >= 4 else 14.5
                det_pt = 13.0 if n_cols >= 4 else 14.0
                for idx, item in enumerate(items[:n_cols]):
                    cx = x + idx * (col_w + gap)
                    if idx > 0:
                        _add_rule(slide, cx - gap / 2, y + 0.06, 0.010, max(0.9, h - 0.14), tokens.border)
                    if isinstance(item, dict):
                        lead = str(item.get("claim") or item.get("title") or "")
                        detail = str(item.get("detail") or item.get("text") or "")
                        lead_lines = max(1, _estimate_wrapped_lines(lead, col_w, lead_pt * 1.05))
                        lead_h = lead_lines * lead_pt * 1.22 / 72.0 + 0.04
                        _add_rich_textbox(
                            slide, cx, y, col_w, lead_h, lead, omml_map,
                            size_pt=lead_pt, color=tokens.primary, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                            line_spacing=1.1,
                        )
                        _add_rich_textbox(
                            slide, cx, y + lead_h + 0.06, col_w, max(0.5, h - lead_h - 0.06), detail, omml_map,
                            size_pt=det_pt, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.22,
                        )
                    else:
                        _add_rich_textbox(
                            slide, cx, y, col_w, h, str(item), omml_map,
                            size_pt=13.0, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.32,
                        )
                return

            cur_y = y
            if block.title:
                _add_rich_textbox(
                    slide, x, cur_y, w, 0.34, block.title, omml_map,
                    size_pt=14.0 if univ_mode else 12.5, color=tokens.primary, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                )
                cur_y += 0.38 if univ_mode else 0.36
            tb = slide.shapes.add_textbox(Inches(x), Inches(cur_y), Inches(w), Inches(max(0.5, h - (cur_y - y))))
            tf = tb.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
            if univ_mode:
                # Projection floor: list text never drops below 14 pt (defense outline rule); fit is handled by editing copy, not shrinking type.
                total_vis = sum(_visible_math_len(str(it.get("claim", "")) + str(it.get("detail", "")) if isinstance(it, dict) else str(it)) for it in items)
                body_pt = 15.0 if (total_vis <= 200 and h >= 3.0) else 14.0
                dot_char = "▪"
                dot_col = tokens.primary
            else:
                body_pt = 14.0 if len(items) <= 4 else 13.0
                dot_char = "—"
                dot_col = tokens.accent
            for idx, item in enumerate(items):
                p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                p.space_after = Pt(12 if len(items) <= 3 else 9)
                p.line_spacing = 1.22 if univ_mode else 1.28
                _apply_hanging_bullet(p, char=dot_char, color=dot_col, indent_in=body_pt * 1.45 / 72.0, size_pct=90)
                if isinstance(item, dict):
                    lead = str(item.get("claim") or item.get("title") or "")
                    detail = str(item.get("detail") or item.get("text") or "")
                    if lead:
                        _append_rich_runs(
                            p, lead + ("：" if detail else ""), omml_map,
                            size_pt=body_pt, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=True,
                        )
                    if detail:
                        _append_rich_runs(
                            p, detail, omml_map,
                            size_pt=body_pt, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                        )
                else:
                    _append_rich_runs(
                        p, str(item), omml_map,
                        size_pt=body_pt, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                    )

        elif block.type == "metric_callouts":
            # Tufte Typographic Numerals: ZERO boxed tiles, ONLY delicate hairlines + bold editorial numbers!
            items = [it for it in block.items if isinstance(it, dict)][:4]
            if not items:
                return
            if w < 6.2:
                # Narrow column: stack vertically as balanced horizontal rows (NO ugly 2+1 L-shape hole!)
                row_h = min(1.38, h / max(1, len(items)))
                for idx, it in enumerate(items):
                    ry = y + idx * row_h
                    if idx > 0:
                        _add_rule(slide, x, ry - 0.06, w, 0.010, tokens.border)
                    is_hi = bool(it.get("highlight"))
                    val_txt = str(it.get("value") or "")
                    lbl_txt = str(it.get("label") or "")
                    delta_txt = str(it.get("delta") or "")
                    val_pt = 23.0 if _visible_math_len(val_txt) <= 10 else 18.5
                    _add_rich_textbox(
                        slide, x, ry + 0.06, w, 0.46, val_txt, omml_map,
                        size_pt=val_pt, color=tokens.accent if is_hi else tokens.primary,
                        ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                        math_color=tokens.accent if is_hi else tokens.primary,
                    )
                    _add_rich_textbox(
                        slide, x, ry + 0.54, w, 0.30, lbl_txt, omml_map,
                        size_pt=12.5, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=True,
                    )
                    if delta_txt:
                        _add_rich_textbox(
                            slide, x, ry + 0.84, w, 0.34, delta_txt, omml_map,
                            size_pt=10.8, color=tokens.subtle, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                        )
            else:
                # Full-width strip: equal editorial columns separated by delicate vertical hairlines
                cols = len(items)
                gap = 0.44
                cw = (w - gap * (cols - 1)) / cols
                for idx, it in enumerate(items):
                    cx = x + idx * (cw + gap)
                    if idx > 0:
                        _add_rule(slide, cx - gap / 2, y + 0.08, 0.010, min(1.35, h - 0.16), tokens.border)
                    is_hi = bool(it.get("highlight"))
                    val_txt = str(it.get("value") or "")
                    lbl_txt = str(it.get("label") or "")
                    delta_txt = str(it.get("delta") or "")
                    val_pt = 27.0 if _visible_math_len(val_txt) <= 10 else 21.0
                    _add_rich_textbox(
                        slide, cx, y + 0.04, cw, 0.54, val_txt, omml_map,
                        size_pt=val_pt, color=tokens.accent if is_hi else tokens.primary,
                        ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                        math_color=tokens.accent if is_hi else tokens.primary,
                    )
                    _add_rich_textbox(
                        slide, cx, y + 0.62, cw, 0.32, lbl_txt, omml_map,
                        size_pt=12.5, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=True,
                    )
                    if delta_txt:
                        _add_rich_textbox(
                            slide, cx, y + 0.96, cw, 0.36, delta_txt, omml_map,
                            size_pt=11.0, color=tokens.subtle, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                        )

        elif block.type == "table":
            headers = block.headers
            rows = block.rows[:10]
            if not headers and not rows:
                return
            cur_y = y
            if block.title:
                _add_rich_textbox(
                    slide, x, cur_y, w, 0.34, block.title, omml_map,
                    size_pt=13.5, color=tokens.primary, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                )
                cur_y += 0.40
            n_cols = len(headers) if headers else len(rows[0])
            n_rows = (1 if headers else 0) + len(rows)
            avail_h = max(0.9, h - (cur_y - y) - 0.06)
            dense_tbl = n_rows >= 9
            compact_tbl = horizontal_points or dense_tbl or (avail_h / max(1, n_rows) < 0.42)
            roomy_tbl = univ_mode and not compact_tbl and avail_h / max(1, n_rows) >= 0.72
            ideal_row_h = (
                min(0.80, max(0.62, avail_h / max(1, n_rows) * 0.80)) if roomy_tbl
                else (0.33 if dense_tbl else (0.38 if compact_tbl else 0.46))
            )
            tbl_h = min(avail_h, ideal_row_h * n_rows + 0.04)
            per_row_h = max(0.24, tbl_h / max(1, n_rows))
            tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(cur_y), Inches(w), Inches(tbl_h))
            tbl = tbl_shape.table
            # Proportional column widths: give col 0 slightly wider allocation and protect numeric/timing columns from splitting
            if n_cols >= 3:
                col_scores = []
                for c_i in range(n_cols):
                    vals = ([headers[c_i]] if c_i < len(headers) else []) + [str(r[c_i]) for r in rows if c_i < len(r)]
                    mx_v = max((_visible_math_len(v) for v in vals), default=4)
                    col_scores.append(max(5.0, min(28.0, float(mx_v) * (1.15 if c_i == 0 else 1.0))))
                tot_sc = sum(col_scores) or 1.0
                for c_i, sc in enumerate(col_scores):
                    tbl.columns[c_i].width = Inches(w * sc / tot_sc)
            for r_obj in tbl.rows:
                r_obj.height = Inches(per_row_h)
            # Strip PowerPoint's default blue table style so our pure LaTeX Booktabs horizontal rules render crisply!
            tbl.first_row = False
            tbl.horz_banding = False
            tbl.vert_banding = False
            tblPr = tbl._tbl.tblPr
            if tblPr is not None:
                old_style = tblPr.find(qn("a:tableStyleId"))
                if old_style is not None:
                    tblPr.remove(old_style)
            hdr_pt = 14.5 if roomy_tbl else (12.0 if dense_tbl else (12.5 if compact_tbl else 13.5))
            cell_pt = 14.0 if roomy_tbl else (11.5 if dense_tbl else (12.0 if compact_tbl else 13.0))
            # Short label column (e.g. a CJK row heading): widen it so the label stays on one line, if that costs < 30 % of the width.
            if n_cols >= 3:
                lbl_vals = ([headers[0]] if headers else []) + [str(r[0]) for r in rows if r]
                lbl_len = max((_visible_math_len(v) for v in lbl_vals), default=0)
                need0 = lbl_len * (max(hdr_pt, cell_pt) / 72.0) * 1.04 + 0.22
                cur0 = tbl.columns[0].width / 914400.0
                if cur0 < need0 <= 0.30 * w:
                    rest_old = w - cur0
                    rest_new = w - need0
                    tbl.columns[0].width = Inches(need0)
                    for c_i in range(1, n_cols):
                        tbl.columns[c_i].width = Inches(tbl.columns[c_i].width / 914400.0 * rest_new / rest_old)
            pad_v = Inches(0.02 if dense_tbl else (0.03 if compact_tbl else 0.05))
            pad_h = Inches(0.06 if dense_tbl else 0.08)
            hi_rows = set(block.highlight_rows)
            # Column alignment: first column and prose columns flush-left (multi-line CJK prose is hard to read centred);
            # columns that are mostly numbers / short codes are centred.
            col_align: list[Any] = []
            for c_i in range(n_cols):
                vals = [str(r[c_i]) for r in rows if c_i < len(r) and str(r[c_i]).strip()]
                cjk_heavy = sum(1 for v in vals if sum(1 for ch in v if ord(ch) > 0x2E80) >= 6)
                is_prose = c_i == 0 or (vals and cjk_heavy / len(vals) >= 0.5)
                col_align.append(PP_ALIGN.LEFT if is_prose else PP_ALIGN.CENTER)
            r_offset = 0
            if headers:
                for c_i, htxt in enumerate(headers):
                    cell = tbl.cell(0, c_i)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = _rgb(tokens.bg)
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    cell.margin_top = cell.margin_bottom = pad_v
                    cell.margin_left = cell.margin_right = pad_h
                    _set_cell_borders(cell, top=(tokens.fg, 19050), bottom=(tokens.fg, 10795))
                    p = cell.text_frame.paragraphs[0]
                    p.alignment = col_align[c_i] if c_i < len(col_align) else PP_ALIGN.CENTER
                    _append_rich_runs(
                        p, str(htxt), omml_map,
                        size_pt=hdr_pt, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=True,
                    )
                r_offset = 1
            for r_i, row in enumerate(rows):
                is_hi = r_i in hi_rows or (row and "ours" in str(row[0]).lower())
                is_last = r_i == len(rows) - 1
                for c_i in range(n_cols):
                    val = str(row[c_i]) if c_i < len(row) else ""
                    cell = tbl.cell(r_i + r_offset, c_i)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = _rgb(tokens.accent_soft if is_hi else tokens.bg)
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    cell.margin_top = cell.margin_bottom = pad_v
                    cell.margin_left = cell.margin_right = pad_h
                    _set_cell_borders(
                        cell,
                        top=None,
                        bottom=(tokens.fg, 19050) if is_last else (tokens.border, 5080),
                    )
                    p = cell.text_frame.paragraphs[0]
                    p.alignment = col_align[c_i] if c_i < len(col_align) else PP_ALIGN.CENTER
                    _append_rich_runs(
                        p, val, omml_map,
                        size_pt=cell_pt,
                        color=(tokens.primary if univ_mode else tokens.accent) if (is_hi and c_i == 0) else tokens.fg,
                        ea_font=tokens.body_font,
                        latin_font=tokens.latin_body_font,
                        bold=is_hi,
                    )

        elif block.type == "theorem":
            # Authentic AMS / Springer Academic Theorem Environment (tight optical height + clean paragraph breaks!)
            is_secondary = block.env_kind in {"Assumption", "Remark"}
            spine_col = tokens.accent if is_secondary else tokens.primary
            inner_w = w - 0.40
            stmt_pt, proof_pt, thm_hdr_pt = 14.0, 13.0, 14.0
            stmt_lines = _estimate_wrapped_lines(block.body, inner_w, stmt_pt * 1.02)
            stmt_paras = max(1, len(block.body.strip().split("\n"))) if block.body.strip() else 0
            stmt_h = (stmt_lines * stmt_pt * 1.22 * 1.2 / 72.0 + max(0, stmt_paras - 1) * 0.11 + 0.04) if stmt_lines else 0.0
            eq_h = 0.96 if block.latex else 0.0
            proof_lines = _estimate_wrapped_lines(block.proof_sketch, inner_w, proof_pt * 1.02)
            proof_h = (proof_lines * proof_pt * 1.22 * 1.2 / 72.0 + 0.16) if proof_lines else 0.0
            hdr_lines = max(1, _estimate_wrapped_lines(block.env_label or block.title or block.env_kind, inner_w, thm_hdr_pt * 1.05))
            hdr_extra = 0.27 * (hdr_lines - 1)
            total_h = min(h, max(1.15, 0.54 + hdr_extra + stmt_h + eq_h + proof_h + 0.16))

            _add_soft_band(slide, x, y, w, total_h, tokens.surface)
            _add_rule(slide, x, y, w, 0.010, tokens.border)
            _add_rule(slide, x, y + total_h, w, 0.010, tokens.border)
            _add_rule(slide, x, y, 0.045, total_h + 0.010, spine_col)

            hdr_txt = block.env_label or block.title or block.env_kind
            cur_y = y + 0.13
            _add_rich_textbox(
                slide, x + 0.22, cur_y, inner_w, 0.30 + hdr_extra, hdr_txt, omml_map,
                size_pt=thm_hdr_pt, color=spine_col, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                math_color=spine_col,
            )
            cur_y += 0.38 + hdr_extra
            if block.body:
                tb_s = slide.shapes.add_textbox(Inches(x + 0.22), Inches(cur_y), Inches(inner_w), Inches(max(0.30, stmt_h)))
                tf_s = tb_s.text_frame
                tf_s.word_wrap = True
                tf_s.margin_left = tf_s.margin_right = tf_s.margin_top = tf_s.margin_bottom = Inches(0)
                raw_paras = [ln.rstrip() for ln in block.body.strip("\n").split("\n") if ln.strip()]
                paras = [ln.strip() for ln in raw_paras]
                # Role of each line: "bullet" ("• ..."), "cont" (indented line right after a bullet), or "plain".
                roles: list[str] = []
                for raw, pln in zip(raw_paras, paras):
                    if pln.startswith("•"):
                        roles.append("bullet")
                    elif roles and roles[-1] in {"bullet", "cont"} and raw[:1] in {" ", "\t", "\u3000"}:
                        roles.append("cont")
                    else:
                        roles.append("plain")
                for p_i, pln in enumerate(paras):
                    p = tf_s.paragraphs[0] if p_i == 0 else tf_s.add_paragraph()
                    nxt_cont = p_i + 1 < len(paras) and roles[p_i + 1] == "cont"
                    p.space_after = Pt(2 if nxt_cont else (7 if len(paras) > 1 else 2))
                    p.line_spacing = 1.22
                    # "• ..." gets a real hanging bullet so wrapped lines align with the text;
                    # an indented line right after a bullet continues it at the same text edge.
                    if roles[p_i] == "bullet":
                        pln = pln.lstrip("•").strip()
                        _apply_hanging_bullet(p, char="•", color=spine_col, indent_in=stmt_pt * 1.2 / 72.0, size_pct=100)
                    elif roles[p_i] == "cont":
                        _apply_hanging_bullet(p, char=None, color=spine_col, indent_in=stmt_pt * 1.2 / 72.0)
                    _append_rich_runs(
                        p, pln, omml_map,
                        size_pt=stmt_pt, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                    )
                cur_y += stmt_h + 0.02
            if block.latex:
                key = block.latex.strip().strip("$").strip()
                omml_xml = omml_map.get(key)
                tag_w = (0.86 if w < 7.0 else 1.12) if block.equation_tag else 0.0
                if omml_xml:
                    eq_pt = 13.8 if (w < 7.0 and len(key) > 58) else (15.5 if w < 7.0 else 18.0)
                    _insert_display_omml(slide, omml_xml, x + 0.22, cur_y, w - 0.38 - tag_w, eq_h - 0.06, tokens, size_pt=eq_pt)
                if block.equation_tag:
                    _add_rich_textbox(
                        slide, x + w - tag_w - 0.12, cur_y, tag_w, eq_h - 0.06, block.equation_tag, omml_map,
                        size_pt=10.2, color=tokens.subtle, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font,
                        italic=True, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE,
                    )
                cur_y += eq_h
            if block.proof_sketch:
                _add_rule(slide, x + 0.22, cur_y + 0.02, inner_w, 0.008, tokens.border)
                cur_y += 0.10
                proof_txt = f"{block.proof_sketch.rstrip(' □')}  □" if block.show_qed else block.proof_sketch.rstrip(" □")
                _add_rich_textbox(
                    slide, x + 0.22, cur_y, inner_w, max(0.28, total_h - (cur_y - y) - 0.08),
                    proof_txt, omml_map,
                    size_pt=proof_pt, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.22,
                )

        elif block.type == "algorithm":
            # Authentic LaTeX algorithm2e / booktabs Pseudocode Block (heavy top/mid/bottom rules + numbered inline OMML steps!)
            steps = block.steps[:14]
            step_pt = 11.4 if len(steps) <= 7 else (10.4 if len(steps) <= 10 else 9.6)
            step_h_each = 0.35 if len(steps) <= 7 else 0.29
            meta_h = (0.28 if block.algo_inputs else 0.0) + (0.28 if block.algo_outputs else 0.0)
            algo_h = min(h, 0.56 + meta_h + max(1, len(steps)) * step_h_each + 0.14)

            _add_rule(slide, x, y, w, 0.022, tokens.fg)
            _add_rich_textbox(
                slide, x + 0.06, y + 0.06, w - 0.12, 0.30, block.title or "Algorithm 1", omml_map,
                size_pt=12.0, color=tokens.fg, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                math_color=tokens.primary,
            )
            _add_rule(slide, x, y + 0.40, w, 0.012, tokens.fg)
            cur_y = y + 0.48
            if block.algo_inputs:
                _add_rich_textbox(
                    slide, x + 0.08, cur_y, w - 0.16, 0.26, f"Input:  {block.algo_inputs}", omml_map,
                    size_pt=10.6, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                )
                cur_y += 0.26
            if block.algo_outputs:
                _add_rich_textbox(
                    slide, x + 0.08, cur_y, w - 0.16, 0.26, f"Output:  {block.algo_outputs}", omml_map,
                    size_pt=10.6, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                )
                cur_y += 0.26
            if block.algo_inputs or block.algo_outputs:
                _add_rule(slide, x, cur_y + 0.02, w, 0.008, tokens.border)
                cur_y += 0.10

            tb = slide.shapes.add_textbox(Inches(x + 0.08), Inches(cur_y), Inches(w - 0.16), Inches(max(0.4, algo_h - (cur_y - y) - 0.08)))
            tf = tb.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
            for idx, st in enumerate(steps, start=1):
                p = tf.paragraphs[0] if idx == 1 else tf.add_paragraph()
                p.space_after = Pt(5 if len(steps) <= 7 else 3.5)
                p.line_spacing = 1.18
                r_num = p.add_run()
                r_num.text = f"{idx:2d}:  "
                _set_run_font(r_num, size_pt=step_pt - 0.6, color=tokens.subtle, ea_font=tokens.mono_font, latin_font=tokens.mono_font)
                _append_rich_runs(
                    p, st, omml_map,
                    size_pt=step_pt, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                )
            _add_rule(slide, x, y + algo_h, w, 0.022, tokens.fg)

        elif block.type == "formula":
            # Authoritative Monograph Equation Band: surface wash + left deep-blue spine + optional concise caption beneath!
            has_cap = bool(block.caption and not block.highlight_terms)
            eq_h = min(h, (1.18 if has_cap else 1.34) if (block.highlight_terms or has_cap) else min(1.52, h))
            box_h = min(h, eq_h + (0.34 if has_cap else 0.0))
            _add_soft_band(slide, x, y, w, box_h, tokens.surface)
            _add_rule(slide, x, y, w, 0.010, tokens.border)
            _add_rule(slide, x, y + box_h, w, 0.010, tokens.border)
            _add_rule(slide, x, y, 0.045, box_h + 0.010, tokens.primary)

            key = block.latex.strip().strip("$").strip()
            omml_xml = omml_map.get(key)
            tag_w = (0.88 if w < 7.0 else 1.15) if block.equation_tag else 0.0
            used_omml = False
            if omml_xml:
                if w >= 7.5:
                    eq_pt = 18.5 if len(key) <= 105 else 15.8
                else:
                    eq_pt = 13.5 if len(key) > 72 else (14.5 if len(key) > 46 else 16.5)
                used_omml = _insert_display_omml(
                    slide, omml_xml, x + 0.16, y + 0.06, w - 0.30 - tag_w, eq_h - 0.10, tokens, size_pt=eq_pt, latex_raw=key
                )
            if not used_omml:
                asset = self._math_gen.render({"latex": block.latex, "caption": block.caption}, tokens, assets_dir / "generated")
                if Path(asset.png_path).is_file():
                    _add_fitted_picture(slide, Path(asset.png_path), x + 0.16, y + 0.06, w - 0.30 - tag_w, eq_h - 0.10)
            if block.equation_tag:
                _add_rich_textbox(
                    slide, x + w - tag_w - 0.10, y, tag_w, eq_h, block.equation_tag, omml_map,
                    size_pt=10.5, color=tokens.subtle, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font,
                    italic=True, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE,
                )
            if has_cap:
                _add_rich_textbox(
                    slide, x + 0.22, y + eq_h - 0.04, w - 0.34, 0.34, block.caption, omml_map,
                    size_pt=11.5, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
                )

            # Horizontal editorial term breakdown strip directly beneath equation
            if block.highlight_terms and h > eq_h + 0.35:
                terms = list(block.highlight_terms.items())[:4]
                ty = y + eq_h + 0.22
                rem_h = h - eq_h - 0.24
                if w >= 7.5 and len(terms) >= 2:
                    n_cols = min(3, len(terms))
                    gap = 0.38
                    cw = (w - gap * (n_cols - 1)) / n_cols
                    for idx, (term, desc) in enumerate(terms[:n_cols]):
                        cx = x + idx * (cw + gap)
                        if idx > 0:
                            _add_rule(slide, cx - gap / 2, ty + 0.04, 0.010, min(1.15, rem_h - 0.08), tokens.border)
                        _add_rich_textbox(
                            slide, cx, ty, cw, 0.34, ensure_math_wrapped(term), omml_map,
                            size_pt=12.8, color=tokens.accent, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=True,
                            math_color=tokens.accent,
                        )
                        _add_rich_textbox(
                            slide, cx, ty + 0.36, cw, max(0.45, rem_h - 0.36), desc, omml_map,
                            size_pt=12.0, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.28,
                        )
                else:
                    tb = slide.shapes.add_textbox(Inches(x), Inches(ty), Inches(w), Inches(rem_h))
                    tf = tb.text_frame
                    tf.word_wrap = True
                    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
                    for idx, (term, desc) in enumerate(terms):
                        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                        p.space_after = Pt(8)
                        p.line_spacing = 1.24
                        _append_rich_runs(
                            p, f"{ensure_math_wrapped(term)}  ", omml_map,
                            size_pt=12.5, color=tokens.accent, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=True, math_color=tokens.accent,
                        )
                        _append_rich_runs(
                            p, f"— {desc}", omml_map,
                            size_pt=12.5, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                        )

        elif block.type == "code":
            # Crisp light editorial code card with dynamic monospace fit & tight vertical hugging
            lines = (block.code or "").splitlines()[:20]
            hi_set = set(block.highlight_lines)
            max_chars = max((len(ln) + 2 for ln in lines), default=40)
            fit_pt_w = ((w - 0.38) * 72.0) / max(1.0, max_chars * 0.61)
            fit_pt_h = ((max(1.2, h - 0.60)) * 72.0) / max(1.0, len(lines) * 1.28)
            c_pt = round(min(10.0, fit_pt_w, fit_pt_h), 1)
            c_pt = max(7.2, c_pt)
            line_step_in = (c_pt * 1.26) / 72.0
            card_h = min(h, max(1.6, 0.50 + len(lines) * line_step_in + 0.24))
            _add_soft_band(slide, x, y, w, card_h, tokens.surface)
            _add_rule(slide, x, y, w, 0.016, tokens.primary)
            _add_rule(slide, x, y + card_h, w, 0.010, tokens.border)
            header_lbl = block.source_ref or block.title or block.language.upper()
            _add_rich_textbox(
                slide, x + 0.16, y + 0.08, w - 0.32, 0.24, header_lbl, omml_map,
                size_pt=9.5, color=tokens.primary, ea_font=tokens.mono_font, latin_font=tokens.mono_font, bold=True,
            )
            _add_rule(slide, x + 0.16, y + 0.34, w - 0.32, 0.008, tokens.border)
            tb = slide.shapes.add_textbox(Inches(x + 0.16), Inches(y + 0.42), Inches(w - 0.32), Inches(max(0.4, card_h - 0.48)))
            tf = tb.text_frame
            tf.word_wrap = False
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
            for idx, ln in enumerate(lines, start=1):
                p = tf.paragraphs[0] if idx == 1 else tf.add_paragraph()
                p.line_spacing = 1.22
                prefix = "▸ " if idx in hi_set else "  "
                run = p.add_run()
                run.text = f"{prefix}{ln}"
                _set_run_font(
                    run,
                    size_pt=c_pt,
                    color=tokens.accent if idx in hi_set else tokens.fg,
                    ea_font=tokens.body_font,
                    latin_font=tokens.mono_font,
                    bold=(idx in hi_set),
                )

        elif block.type in {"callout", "quote"}:
            # Zero-Box Editorial Pull-Note: NO 4-sided rectangle! Just an open borderless text column with a crisp 2.2pt hanging rule!
            tone_color = {
                "info": tokens.primary,
                "accent": tokens.accent,
                "ok": tokens.ok,
                "warn": tokens.warn,
            }.get(block.tone, tokens.primary)
            est_lines = max(2, _estimate_wrapped_lines(block.body, max(1.5, w - 0.22), 14.3))
            tall_math = min(3, block.body.count("\\frac"))  # a stacked fraction makes its line taller
            fit_h = min(h, max(0.84, (0.36 if block.title else 0.06) + est_lines * 0.30 + 0.10 + 0.14 * tall_math))
            _add_rule(slide, x, y + 0.03, 0.036, fit_h - 0.06, tone_color)
            cur_y = y
            if block.title:
                _add_rich_textbox(
                    slide, x + 0.18, cur_y, w - 0.22, 0.30, block.title, omml_map,
                    size_pt=14.0, color=tone_color, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                )
                cur_y += 0.36
            _add_rich_textbox(
                slide, x + 0.18, cur_y, w - 0.22, max(0.35, fit_h - (cur_y - y)), block.body, omml_map,
                size_pt=14.0, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                italic=(block.type == "quote"), line_spacing=1.24,
            )

        elif block.type == "chart_spec":
            cap_h = 0.32 if block.caption else 0.0
            prefer_native = bool(block.spec.get("native_chart", False))
            if prefer_native and self._add_native_chart(slide, block.spec, x, y, w, h - cap_h, tokens):
                pass
            else:
                img_path = self._resolve_block_asset(block, tokens, assets_dir)
                if img_path and img_path.is_file():
                    _add_fitted_picture(slide, img_path, x, y, w, h - cap_h)
            if block.caption:
                _add_rich_textbox(
                    slide, x, y + h - 0.28, w, 0.26, block.caption, omml_map,
                    size_pt=10.0, color=tokens.subtle, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, align=PP_ALIGN.CENTER,
                )

        elif block.type in {"visual_ref", "diagram_spec"}:
            cap_h = 0.32 if block.caption else 0.0
            img_path = self._resolve_block_asset(block, tokens, assets_dir)
            if img_path and img_path.is_file():
                is_video = block.media_type == "video" or img_path.suffix.lower() in _VIDEO_EXTS
                if is_video:
                    exp_poster = Path(block.poster_frame_path) if block.poster_frame_path else None
                    if exp_poster and not exp_poster.is_absolute():
                        exp_poster = assets_dir / block.poster_frame_path
                    poster = _ensure_video_poster(img_path, exp_poster, assets_dir / "video_posters", tokens)
                    ar = _image_aspect(poster)
                    max_w, max_h = w, max(0.8, h - cap_h)
                    if ar >= max_w / max_h:
                        vw, vh = max_w, max_w / ar
                    else:
                        vh, vw = max_h, max_h * ar
                    vx = x + (max_w - vw) / 2.0
                    vy = y if img_valign == "top" else y + (max_h - vh) / 2.0
                    mime = _VIDEO_MIMES.get(img_path.suffix.lower(), "video/mp4")
                    mv = slide.shapes.add_movie(
                        str(img_path),
                        Inches(vx),
                        Inches(vy),
                        Inches(vw),
                        Inches(vh),
                        poster_frame_image=str(poster),
                        mime_type=mime,
                    )
                    _set_shape_name(mv, f"SD_Video_{img_path.stem[:24]}")
                    _configure_video_timing(
                        slide,
                        int(mv.shape_id),
                        autoplay=bool(block.autoplay),
                        loop=bool(block.loop),
                    )
                else:
                    # Native picture insertion preserves animated .gif frames as well as static PNG/JPG!
                    _add_fitted_picture(slide, img_path, x, y, w, h - cap_h, valign=img_valign)
            if block.caption:
                _add_rich_textbox(
                    slide, x, y + h - 0.28, w, 0.26, block.caption, omml_map,
                    size_pt=11.0, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, align=PP_ALIGN.CENTER,
                    name="SD_Caption",
                )

        elif block.type == "references":
            tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
            tf = tb.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
            for idx, item in enumerate(block.items[:14]):
                p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                p.space_after = Pt(6)
                _append_rich_runs(
                    p, f"[{idx + 1}] {item}", omml_map,
                    size_pt=11.0, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                )

    def _build_cover_slide(
        self, slide: Any, unit: PresentationUnit, ir: PresentationIR, tokens: ThemeTokens, omml_map: dict[str, str], w_in: float, h_in: float
    ) -> None:
        """Editorial Swiss/Academic Cover: Zero heavy solid blocks! Crisp typography, negative space, bottom 4-step narrative strip."""
        _set_slide_bg(slide, tokens.bg)
        mx = 0.92
        inner_w = w_in - 2 * mx

        if getattr(ir.meta, "chrome_style", "editorial") == "university_header":
            # Standard Chinese Engineering University PhD Defense Cover
            _add_rule(slide, 0.0, 0.0, w_in, 0.96, tokens.primary, name="SD_HeaderBar")
            inst = (ir.meta.header_institution or "中国地质大学（武汉）").strip()
            _add_rich_textbox(
                slide, mx, 0.16, inner_w, 0.38, f"CUG  |  {inst}博士学位论文答辩", omml_map,
                size_pt=16.5, color="FFFFFF", ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                name="SD_Meta",
            )
            _add_rich_textbox(
                slide, mx, 0.56, inner_w, 0.26, "CHINA UNIVERSITY OF GEOSCIENCES (WUHAN)  ·  DOCTORAL DISSERTATION DEFENSE", omml_map,
                size_pt=9.2, color="B8CFE6", ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                name="SD_Meta",
            )
            _add_rule(slide, mx, 1.56, 0.065, 2.02, tokens.primary)
            title_txt = ir.meta.title or unit.assertion
            t_pt = 30.0 if len(title_txt) <= 28 else 26.5
            _add_rich_textbox(
                slide, mx + 0.28, 1.52, inner_w - 0.30, 1.32, title_txt, omml_map,
                size_pt=t_pt, color=tokens.fg, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True, line_spacing=1.20,
            )
            sub = ir.meta.subtitle or unit.subtitle
            if sub:
                _add_rich_textbox(
                    slide, mx + 0.28, 2.86, inner_w - 0.30, 0.72, sub, omml_map,
                    size_pt=14.0, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, italic=True, line_spacing=1.26,
                )
            _add_rule(slide, mx, 4.30, inner_w, 0.018, tokens.primary)
            _add_rule(slide, mx, 4.345, inner_w, 0.008, tokens.border)
            meta_parts: list[str] = []
            if ir.meta.authors:
                meta_parts.append("  ｜  ".join(ir.meta.authors))
            aff_venue = "  ｜  ".join(x for x in (ir.meta.affiliation, ir.meta.venue_or_date) if x)
            if aff_venue:
                meta_parts.append(aff_venue)
            if meta_parts:
                _add_rich_textbox(
                    slide, mx, 4.58, inner_w, 0.90, "\n".join(meta_parts), omml_map,
                    size_pt=13.5, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.55,
                )
            if ir.narrative_arc.sections:
                _add_soft_band(slide, 0.0, h_in - 1.18, w_in, 1.18, tokens.surface)
                _add_rule(slide, 0.0, h_in - 1.18, w_in, 0.012, tokens.border)
                secs = ir.narrative_arc.sections[:6]
                col_w = inner_w / len(secs)
                for idx, sec in enumerate(secs, start=1):
                    cx = mx + (idx - 1) * col_w
                    if idx > 1:
                        _add_rule(slide, cx - 0.12, h_in - 0.98, 0.010, 0.74, tokens.border)
                    _add_rich_textbox(
                        slide, cx, h_in - 1.02, col_w - 0.16, 0.26, f"PART {idx:02d}", omml_map,
                        size_pt=10.0, color=tokens.primary, ea_font=tokens.mono_font, latin_font=tokens.mono_font, bold=True,
                        name="SD_Meta",
                    )
                    _add_rich_textbox(
                        slide, cx, h_in - 0.72, col_w - 0.16, 0.50, sec.title, omml_map,
                        size_pt=13.0, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=True,
                    )
            return

        # Single disciplined institutional hairline (editorial mode)
        _add_rule(slide, 0.0, 0.0, w_in, 0.045, tokens.primary)

        # Genre kicker
        genre_label = {
            "phd-defense": "DOCTORAL DISSERTATION DEFENSE  ·  博士学位论文答辩",
            "paper-reading": "LITERATURE READING SEMINAR  ·  经典学术论文精读研讨",
            "lab-meeting": "LAB GROUP SEMINAR  ·  课题组学术研讨汇报",
            "conference-oral": "CONFERENCE ORAL PRESENTATION  ·  国际学术会议口头报告",
            "tech-rfc": "ARCHITECTURE & DESIGN REVIEW  ·  工程架构评审",
        }.get(ir.meta.genre, ir.meta.genre.upper())
        _add_rich_textbox(
            slide, mx, 0.82, inner_w, 0.28, genre_label, omml_map,
            size_pt=9.8, color=tokens.accent, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=True,
        )

        # Monumental Serif Display Title
        title_txt = ir.meta.title or unit.assertion
        t_pt = 34.0 if len(title_txt) <= 24 else 29.0
        _add_rich_textbox(
            slide, mx, 1.24, inner_w * 0.94, 1.48, title_txt, omml_map,
            size_pt=t_pt, color=tokens.fg, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True, line_spacing=1.18,
        )

        # Subtitle / Original English title in refined serif italic
        sub = ir.meta.subtitle or unit.subtitle
        if sub:
            _add_rich_textbox(
                slide, mx, 2.78, inner_w * 0.88, 0.68, sub, omml_map,
                size_pt=14.8, color=tokens.muted, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, italic=True, line_spacing=1.26,
            )

        # Central Research Question or Thesis preview (open left-rule pull line)
        thesis = ir.narrative_arc.central_question or ir.narrative_arc.thesis_statement
        if thesis:
            _add_rule(slide, mx, 3.68, 0.040, 0.64, tokens.primary)
            _add_rich_textbox(
                slide, mx + 0.22, 3.66, inner_w * 0.86, 0.70, thesis, omml_map,
                size_pt=13.2, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.30,
            )

        # Classical editorial double-rule separating thesis from author colophon
        _add_rule(slide, mx, 4.76, inner_w, 0.018, tokens.primary)
        _add_rule(slide, mx, 4.805, inner_w, 0.008, tokens.border)

        # Authors & Venue
        meta_parts: list[str] = []
        if ir.meta.authors:
            meta_parts.append("  ·  ".join(ir.meta.authors))
        aff_venue = "   |   ".join(x for x in (ir.meta.affiliation, ir.meta.venue_or_date) if x)
        if aff_venue:
            meta_parts.append(aff_venue)
        if meta_parts:
            _add_rich_textbox(
                slide, mx, 4.98, inner_w, 0.76, "\n".join(meta_parts), omml_map,
                size_pt=11.4, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.45,
            )

        # Bottom horizontal narrative arc preview strip (quiet subtle wash, zero heavy boxes)
        if ir.narrative_arc.sections:
            _add_soft_band(slide, 0.0, h_in - 1.15, w_in, 1.15, tokens.surface)
            _add_rule(slide, 0.0, h_in - 1.15, w_in, 0.010, tokens.border)
            secs = ir.narrative_arc.sections[:6]
            col_w = inner_w / len(secs)
            sec_pt = 10.6 if len(secs) >= 6 else (11.2 if len(secs) == 5 else 12.0)
            for idx, sec in enumerate(secs, start=1):
                cx = mx + (idx - 1) * col_w
                if idx > 1:
                    _add_rule(slide, cx - 0.12, h_in - 0.96, 0.010, 0.72, tokens.border)
                _add_rich_textbox(
                    slide, cx, h_in - 0.98, col_w - 0.18, 0.24, f"PART {idx:02d}", omml_map,
                    size_pt=8.4 if len(secs) >= 6 else 8.8, color=tokens.primary, ea_font=tokens.mono_font, latin_font=tokens.mono_font, bold=True,
                    name="SD_Meta",
                )
                _add_rich_textbox(
                    slide, cx, h_in - 0.72, col_w - 0.18, 0.50, sec.title, omml_map,
                    size_pt=sec_pt, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=True,
                )

    def _build_section_divider(
        self,
        slide: Any,
        unit: PresentationUnit,
        ir: PresentationIR,
        tokens: ThemeTokens,
        omml_map: dict[str, str],
        sec_map: dict[str, tuple[int, str]],
        w_in: float,
        h_in: float,
    ) -> None:
        """Calm Editorial or University Section Break."""
        _set_slide_bg(slide, tokens.surface)
        mx = 1.05
        inner_w = w_in - 2 * mx
        sec_num, sec_title = sec_map.get(unit.section_id, (1, unit.assertion))

        if getattr(ir.meta, "chrome_style", "editorial") == "university_header":
            _add_rule(slide, 0.0, 0.0, w_in, 0.60, tokens.primary, name="SD_HeaderBar")
            inst = (ir.meta.header_institution or "中国地质大学（武汉）").strip()
            _add_rich_textbox(
                slide, 0.60, 0.14, 6.0, 0.34, f"CUG  |  {inst}博士学位论文答辩", omml_map,
                size_pt=11.0, color="FFFFFF", ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=True, valign=MSO_ANCHOR.MIDDLE, name="SD_Meta",
            )
            n_secs = max(1, len(sec_map))
            _add_rich_textbox(
                slide, mx, 1.38, 3.6, 0.28, f"PART {sec_num:02d}  /  {n_secs:02d}", omml_map,
                size_pt=10.0, color=tokens.primary, ea_font=tokens.mono_font, latin_font=tokens.mono_font, bold=True, name="SD_Meta",
            )
            _add_rich_textbox(
                slide, mx, 1.66, 2.2, 1.24, f"{sec_num:02d}", omml_map,
                size_pt=62.0, color="CBD5E1", ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
            )
            _add_rule(slide, mx, 2.94, 0.85, 0.040, tokens.primary)
            _add_rich_textbox(
                slide, mx, 3.16, inner_w, 0.96, unit.assertion or sec_title, omml_map,
                size_pt=28.0, color=tokens.primary, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
            )
            sub_txt = unit.subtitle
            if sub_txt:
                _add_rich_textbox(
                    slide, mx, 4.18, inner_w * 0.88, 0.72, sub_txt, omml_map,
                    size_pt=15.0, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.35,
                )
            _add_rule(slide, mx, h_in - 1.50, inner_w, 0.010, tokens.border)
            secs = list(sec_map.items())[:6]
            if secs:
                cw = inner_w / len(secs)
                for i, (s_id, (idx, stitle)) in enumerate(secs):
                    cx = mx + i * cw
                    is_cur = s_id == unit.section_id
                    if is_cur:
                        _add_rule(slide, cx, h_in - 1.51, cw - 0.24, 0.040, tokens.primary)
                    _add_rich_textbox(
                        slide, cx, h_in - 1.34, cw - 0.18, 0.24, f"{idx:02d}", omml_map,
                        size_pt=9.2, color=tokens.primary if is_cur else tokens.subtle, ea_font=tokens.mono_font, latin_font=tokens.mono_font, bold=is_cur, name="SD_Meta",
                    )
                    _add_rich_textbox(
                        slide, cx, h_in - 1.08, cw - 0.18, 0.60, stitle, omml_map,
                        size_pt=11.4 if is_cur else 10.4, color=tokens.fg if is_cur else tokens.subtle,
                        ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=is_cur,
                    )
            return

        # Single disciplined institutional top bar (editorial mode)
        _add_rule(slide, 0.0, 0.0, w_in, 0.042, tokens.primary)

        # Chapter eyebrow + oversized subtle numeral
        n_secs = max(1, len(sec_map))
        _add_rich_textbox(
            slide, mx, 1.24, 3.0, 0.24, f"SECTION {sec_num:02d}  /  {n_secs:02d}", omml_map,
            size_pt=9.2, color=tokens.accent, ea_font=tokens.mono_font, latin_font=tokens.mono_font, bold=True,
            name="SD_Meta",
        )
        _add_rich_textbox(
            slide, mx, 1.50, 2.2, 1.28, f"{sec_num:02d}", omml_map,
            size_pt=64.0, color=tokens.border, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
        )
        _add_rule(slide, mx, 2.82, 0.72, 0.036, tokens.accent)

        # Chapter Title + Guiding Question
        _add_rich_textbox(
            slide, mx, 3.06, inner_w, 0.92, sec_title, omml_map,
            size_pt=30.0, color=tokens.fg, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
        )
        sub_txt = unit.question_hook or unit.subtitle
        if sub_txt:
            _add_rich_textbox(
                slide, mx, 4.02, inner_w * 0.85, 0.85, sub_txt, omml_map,
                size_pt=15.0, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.35,
            )

        # Clean Horizontal Progress Stepper along bottom (visually balances the slide!)
        _add_rule(slide, mx, h_in - 1.55, inner_w, 0.010, tokens.border)
        secs = list(sec_map.items())[:6]
        if secs:
            cw = inner_w / len(secs)
            cur_pt = 11.2 if len(secs) >= 6 else 12.0
            dim_pt = 10.4 if len(secs) >= 6 else 11.2
            for i, (s_id, (idx, stitle)) in enumerate(secs):
                cx = mx + i * cw
                is_cur = s_id == unit.section_id
                if is_cur:
                    _add_rule(slide, cx, h_in - 1.56, cw - 0.24, 0.035, tokens.primary)
                _add_rich_textbox(
                    slide, cx, h_in - 1.38, cw - 0.18, 0.24, f"{idx:02d}", omml_map,
                    size_pt=9.2, color=tokens.primary if is_cur else tokens.subtle, ea_font=tokens.mono_font, latin_font=tokens.mono_font, bold=is_cur,
                    name="SD_Meta",
                )
                _add_rich_textbox(
                    slide, cx, h_in - 1.12, cw - 0.18, 0.64, stitle, omml_map,
                    size_pt=cur_pt if is_cur else dim_pt, color=tokens.fg if is_cur else tokens.subtle,
                    ea_font=tokens.body_font, latin_font=tokens.latin_body_font, bold=is_cur,
                )

    def _build_content_slide(
        self,
        slide: Any,
        unit: PresentationUnit,
        ir: PresentationIR,
        tokens: ThemeTokens,
        omml_map: dict[str, str],
        slide_idx: int,
        total_slides: int,
        assets_dir: Path,
        w_in: float,
        h_in: float,
    ) -> None:
        _set_slide_bg(slide, tokens.bg)
        y0 = self._draw_editorial_chrome(slide, unit, ir, tokens, omml_map, slide_idx, total_slides, w_in, h_in)

        univ_mode = getattr(ir.meta, "chrome_style", "editorial") == "university_header"
        x0 = 0.60 if univ_mode else 0.68
        cw = w_in - 2 * x0
        ch = (h_in - (0.52 if univ_mode else 0.56)) - y0
        blocks = unit.blocks
        if not blocks:
            return

        # Content-Aware Aspect-Ratio Auto-Routing (editorial mode only; university_header respects explicit figure_left_bullets_right!)
        intent = unit.layout_intent
        if (
            not univ_mode
            and intent == "visual_dominant_split"
            and len(blocks) == 2
            and blocks[0].type in {"visual_ref", "diagram_spec", "chart_spec"}
            and blocks[1].type == "key_points"
        ):
            p = self._resolve_block_asset(blocks[0], tokens, assets_dir)
            if p and p.is_file() and _image_aspect(p) >= 1.95:
                intent = "visual_top_columns_bottom"

        # Single block: optically centered vertically inside canvas!
        block_shape_groups: list[list[int]] = []

        def _render_tracked(
            blk: ContentBlock, bx: float, by: float, bw: float, bh: float, *, horizontal_points: bool = False, img_valign: str = "middle"
        ) -> None:
            before = {sh.shape_id for sh in slide.shapes}
            self._render_block(
                slide, blk, bx, by, bw, bh, tokens, omml_map, assets_dir,
                horizontal_points=horizontal_points, univ_mode=univ_mode, img_valign=img_valign,
            )
            added = [sh.shape_id for sh in slide.shapes if sh.shape_id not in before]
            if added:
                block_shape_groups.append(added)

        def _static_visual_aspect(blk: ContentBlock) -> float | None:
            if blk.type not in {"visual_ref", "diagram_spec", "chart_spec"} or blk.media_type == "video":
                return None
            p = self._resolve_block_asset(blk, tokens, assets_dir)
            if not p or not p.is_file() or p.suffix.lower() in _VIDEO_EXTS:
                return None
            return _image_aspect(p)

        # University mode: a wide figure (aspect >= 2) squeezed into the left 64% column ends up short and leaves the
        # lower half of the slide empty; put it on top at full width and lay the points out in columns underneath.
        if (
            univ_mode
            and intent == "figure_left_bullets_right"
            and len(blocks) == 2
            and blocks[1].type == "key_points"
            and 2 <= len(blocks[1].items) <= 4
            and (_static_visual_aspect(blocks[0]) or 0.0) >= 2.0
        ):
            intent = "visual_top_columns_bottom"

        if len(blocks) == 1:
            est_h = min(ch, self._estimate_block_height(blocks[0], cw, assets_dir, tokens))
            if blocks[0].type in {"visual_ref", "chart_spec", "diagram_spec"}:
                pad_top = 0.0
            elif univ_mode:
                pad_top = max(0.0, min(0.45, (ch - est_h) * 0.30))
            else:
                pad_top = max(0.0, (ch - est_h) * 0.42)
            _render_tracked(blocks[0], x0, y0 + pad_top, cw, ch - pad_top)
        elif intent == "figure_left_bullets_right":
            # Standard Engineering PhD Defense Backbone: Large HD thesis figure on left (64-65%) + >=14pt points on right.
            # Both columns start at the same top edge so the figure and the first point line up.
            # A theorem on the right needs the width more than the (usually squarish) figure on the left does.
            left_w = cw * (0.55 if (univ_mode and len(blocks) > 1 and blocks[1].type == "theorem") else 0.645)
            gap = 0.34
            right_x = x0 + left_w + gap
            right_w = cw - left_w - gap
            _render_tracked(blocks[0], x0, y0, left_w, ch, img_valign="top")
            _add_rule(slide, x0 + left_w + gap / 2, y0 + 0.04, 0.008, ch - 0.12, tokens.border)
            right_blocks = blocks[1:]
            r_total = sum(self._estimate_block_height(b, right_w, assets_dir, tokens) for b in right_blocks) + 0.22 * (len(right_blocks) - 1)
            r_off = 0.04 if univ_mode else max(0.0, (ch - min(ch, r_total)) * 0.28)
            slot_h = (ch - r_off - 0.22 * (len(right_blocks) - 1)) / max(1, len(right_blocks))
            for i, blk in enumerate(right_blocks):
                _render_tracked(blk, right_x, y0 + r_off + i * (slot_h + 0.22), right_w, slot_h)
        elif intent == "top_banner_split":
            # Top banner (formula / mechanism callout / wide figure) + bottom 1- or 2-column split
            top_blk = blocks[0]
            bot_blocks = blocks[1:]
            both_tables = len(bot_blocks) >= 2 and bot_blocks[0].type == "table" and bot_blocks[1].type == "table"
            single_bot_table = len(bot_blocks) == 1 and bot_blocks[0].type == "table"
            if top_blk.type in {"visual_ref", "diagram_spec", "chart_spec"}:
                top_h = ch * (0.43 if both_tables else (0.56 if single_bot_table else 0.50))
            elif top_blk.type == "formula":
                top_h = 1.56 if top_blk.caption else 1.32
            else:
                top_h = min(ch * 0.34, max(0.82, self._estimate_block_height(top_blk, cw, assets_dir, tokens) + 0.08))
            _render_tracked(top_blk, x0, y0, cw, top_h, img_valign="top")
            sep_y = y0 + top_h + 0.08
            _add_rule(slide, x0, sep_y, cw, 0.008, tokens.border)
            bot_y = sep_y + 0.12
            bot_h = max(1.2, (y0 + ch) - bot_y)
            if len(bot_blocks) == 1:
                _render_tracked(bot_blocks[0], x0, bot_y, cw, bot_h, horizontal_points=single_bot_table, img_valign="top")
            else:
                if both_tables:
                    c0 = max(2, len(bot_blocks[0].headers))
                    c1 = max(2, len(bot_blocks[1].headers))
                    left_ratio = max(0.34, min(0.62, c0 / float(c0 + c1)))
                elif bot_blocks[0].type in {"visual_ref", "diagram_spec", "chart_spec"}:
                    left_ratio = 0.60 if univ_mode else 0.56
                elif bot_blocks[0].type == "table":
                    left_ratio = 0.56
                else:
                    left_ratio = 0.50
                gap = 0.30 if both_tables else 0.34
                lw = (cw - gap) * left_ratio
                rw = cw - gap - lw
                _render_tracked(bot_blocks[0], x0, bot_y, lw, bot_h, horizontal_points=(bot_blocks[0].type == "table"), img_valign="top")
                _render_tracked(bot_blocks[1], x0 + lw + gap, bot_y, rw, bot_h, horizontal_points=(bot_blocks[1].type == "table"), img_valign="top")
        elif intent == "theorem_left_visual_right":
            # Left theorem/proof column (52%) + Right top diagram + bottom boundary/mechanism note (46%) — Slides 9, 14
            left_w = cw * 0.52
            gap = 0.34
            rx = x0 + left_w + gap
            rw = cw - left_w - gap
            _render_tracked(blocks[0], x0, y0 + (0.0 if univ_mode else 0.06), left_w, ch - 0.12)
            right_blocks = blocks[1:]
            if len(right_blocks) == 1:
                _render_tracked(right_blocks[0], rx, y0, rw, ch, img_valign="top")
            else:
                ar_r = _static_visual_aspect(right_blocks[0])
                top_rh = min(ch * 0.55, rw / ar_r) if (univ_mode and ar_r) else ch * 0.55
                _render_tracked(right_blocks[0], rx, y0, rw, top_rh, img_valign="top")
                _add_rule(slide, rx, y0 + top_rh + 0.12, rw, 0.008, tokens.border)
                _render_tracked(right_blocks[1], rx, y0 + top_rh + 0.26, rw, ch - top_rh - 0.26)
        elif intent == "dual_visuals_plus_note":
            # Dual side-by-side HD figures + optional concise bottom takeaway bar — Slide 15, B3 Slide 42
            has_note = len(blocks) >= 3
            top_h = ch * (0.78 if has_note else 1.0)
            gap = 0.28
            lw = (cw - gap) * 0.52
            rw = cw - gap - lw
            if univ_mode and has_note:
                # Shrink the figure row to the taller figure's natural height so the note sits right under the figures.
                ar0, ar1 = _static_visual_aspect(blocks[0]), _static_visual_aspect(blocks[1])
                if ar0 and ar1:
                    # Split width so both figures get the same height, then cap by the available row height.
                    lw = (cw - gap) * ar0 / (ar0 + ar1)
                    rw = cw - gap - lw
                    nat_h = lw / ar0
                    note_need = self._estimate_block_height(blocks[2], cw, assets_dir, tokens) + 0.30
                    top_h = min(nat_h, max(ch * 0.55, ch - note_need))
            _render_tracked(blocks[0], x0, y0, lw, top_h, img_valign="top")
            _render_tracked(blocks[1], x0 + lw + gap, y0, rw, top_h, img_valign="top")
            if has_note:
                sep_y = y0 + top_h + 0.08
                _add_rule(slide, x0, sep_y, cw, 0.008, tokens.border)
                _render_tracked(blocks[2], x0, sep_y + 0.12, cw, max(0.70, (y0 + ch) - (sep_y + 0.12)))
        elif intent == "grid_2x2":
            # 2x2 clean academic cards (surface wash + deep-blue left spine) — Slide 36 (4 Innovations), B5 (4 Proofs)
            gap_x, gap_y = 0.32, 0.26
            card_w = (cw - gap_x) / 2.0
            card_h = (ch - gap_y) / 2.0
            card_title_pt, card_body_pt = (15.0, 14.0) if univ_mode else (13.5, 12.6)
            grid_off = 0.0
            if univ_mode:
                # Cards hug their text (same height across the grid) and the grid is placed a little above centre.
                need = 0.0
                for blk in blocks[:4]:
                    n_lines = _estimate_wrapped_lines(blk.body, card_w - 0.32, card_body_pt * 1.03)
                    need = max(need, (0.62 if (blk.title or blk.env_label) else 0.18) + n_lines * card_body_pt * 1.24 * 1.2 / 72.0 + 0.26)
                card_h = min(card_h, max(1.30, need))
                grid_off = max(0.0, (ch - (2 * card_h + gap_y)) * 0.32)
            for idx, blk in enumerate(blocks[:4]):
                row_i, col_i = divmod(idx, 2)
                cx = x0 + col_i * (card_w + gap_x)
                cy = y0 + grid_off + row_i * (card_h + gap_y)
                _add_soft_band(slide, cx, cy, card_w, card_h, tokens.surface)
                _add_rule(slide, cx, cy, card_w, 0.008, tokens.border)
                _add_rule(slide, cx, cy + card_h, card_w, 0.008, tokens.border)
                _add_rule(slide, cx, cy, 0.050, card_h + 0.008, tokens.primary)
                title_t = blk.title or blk.env_label
                body_t = blk.body
                if title_t:
                    _add_rich_textbox(
                        slide, cx + 0.20, cy + 0.14, card_w - 0.32, 0.42, title_t, omml_map,
                        size_pt=card_title_pt, color=tokens.primary, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font,
                        bold=True, line_spacing=1.18,
                    )
                if body_t:
                    _add_rich_textbox(
                        slide, cx + 0.20, cy + (0.62 if title_t else 0.18), card_w - 0.32, card_h - (0.74 if title_t else 0.30), body_t, omml_map,
                        size_pt=card_body_pt, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                        line_spacing=1.24,
                    )
        elif intent == "table_top_summary_bottom":
            # Top 3-line academic table + concise bottom takeaway strip
            has_bot = len(blocks) >= 2
            top_h = ch * (0.76 if has_bot else 1.0)
            _render_tracked(blocks[0], x0, y0, cw, top_h)
            if has_bot:
                sep_y = y0 + top_h + 0.08
                _add_rule(slide, x0, sep_y, cw, 0.008, tokens.border)
                _render_tracked(blocks[1], x0, sep_y + 0.12, cw, max(0.72, (y0 + ch) - (sep_y + 0.12)))
        elif intent == "timeline_plus_5grid":
            # Top 4-stage progressive timeline + bottom 5-card panorama (3 top + 2 bottom)
            stages = blocks[0].items[:4]
            top_h = 1.12
            st_t_pt, st_d_pt = (13.0, 12.0) if univ_mode else (11.0, 9.8)
            br_lead_pt, br_sub_pt, br_det_pt = (13.5, 11.0, 12.5) if univ_mode else (11.4, 9.6, 10.4)
            n_st = max(1, len(stages))
            arr_w = 0.28
            st_w = (cw - arr_w * (n_st - 1)) / n_st
            stage_bgs = ("F1F5F9", "E6EFF8", "D5E4F4", tokens.primary)
            for idx, st in enumerate(stages):
                sx = x0 + idx * (st_w + arr_w)
                is_last = idx == n_st - 1
                bg_hex = stage_bgs[min(idx, 3)]
                _add_soft_band(slide, sx, y0, st_w, top_h, bg_hex)
                if not is_last:
                    _add_rule(slide, sx, y0, st_w, 0.010, tokens.border)
                    _add_rule(slide, sx, y0 + top_h, st_w, 0.010, tokens.border)
                if isinstance(st, dict):
                    t_s = str(st.get("claim") or st.get("title") or "")
                    d_s = str(st.get("detail") or st.get("text") or "")
                else:
                    t_s, d_s = str(st), ""
                _add_rich_textbox(
                    slide, sx + 0.12, y0 + 0.09, st_w - 0.24, 0.34, t_s, omml_map,
                    size_pt=st_t_pt, color="FFFFFF" if is_last else tokens.primary,
                    ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                )
                if d_s:
                    _add_rich_textbox(
                        slide, sx + 0.12, y0 + 0.45, st_w - 0.24, top_h - 0.50, d_s, omml_map,
                        size_pt=st_d_pt, color="FFFFFF" if is_last else tokens.fg,
                        ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.12,
                    )
                if idx < n_st - 1:
                    _add_rich_textbox(
                        slide, sx + st_w, y0 + 0.30, arr_w, 0.42, "→", omml_map,
                        size_pt=15.0, color=tokens.primary, ea_font=tokens.body_font, latin_font=tokens.latin_body_font,
                        bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
                    )
            sep_y = y0 + top_h + 0.12
            _add_rule(slide, x0, sep_y, cw, 0.008, tokens.border)
            bot_y = sep_y + 0.14
            bot_h = (y0 + ch) - bot_y
            branches = blocks[1].items[:5] if len(blocks) >= 2 else []
            gap_x, gap_y = 0.22, 0.18
            row_h = (bot_h - gap_y) / 2.0

            def _draw_branch(item: Any, bx: float, by: float, bw: float, bh: float) -> None:
                _add_soft_band(slide, bx, by, bw, bh, tokens.surface)
                _add_rule(slide, bx, by, bw, 0.008, tokens.border)
                _add_rule(slide, bx, by + bh, bw, 0.008, tokens.border)
                _add_rule(slide, bx, by, 0.045, bh + 0.008, tokens.primary)
                if isinstance(item, dict):
                    lead = str(item.get("claim") or item.get("title") or "")
                    sub = str(item.get("sub") or item.get("refs") or "")
                    det = str(item.get("detail") or item.get("text") or "")
                else:
                    lead, sub, det = str(item), "", ""
                cy = by + 0.10
                inner_bw = bw - 0.26
                if lead:
                    lead_h = max(1, _estimate_wrapped_lines(lead, inner_bw, br_lead_pt * 1.05)) * br_lead_pt * 1.2 / 72.0 + 0.04
                    _add_rich_textbox(
                        slide, bx + 0.16, cy, inner_bw, lead_h, lead, omml_map,
                        size_pt=br_lead_pt, color=tokens.primary, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                        line_spacing=1.08,
                    )
                    cy += lead_h + 0.03
                if sub:
                    sub_h = max(1, _estimate_wrapped_lines(sub, inner_bw, br_sub_pt * 1.02)) * br_sub_pt * 1.12 * 1.2 / 72.0 + 0.04
                    _add_rich_textbox(
                        slide, bx + 0.16, cy, inner_bw, sub_h, sub, omml_map,
                        size_pt=br_sub_pt, color=tokens.muted, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.12,
                    )
                    cy += sub_h + 0.06
                if det:
                    _add_rich_textbox(
                        slide, bx + 0.16, cy, inner_bw, max(0.45, (by + bh) - cy - 0.06), det, omml_map,
                        size_pt=br_det_pt, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.16,
                    )

            r1_items = branches[:3]
            if r1_items:
                w3 = (cw - gap_x * 2) / 3.0
                for j, it in enumerate(r1_items):
                    _draw_branch(it, x0 + j * (w3 + gap_x), bot_y, w3, row_h)
            r2_items = branches[3:5]
            if r2_items:
                w2 = (cw - gap_x) / 2.0
                for j, it in enumerate(r2_items):
                    _draw_branch(it, x0 + j * (w2 + gap_x), bot_y + row_h + gap_y, w2, row_h)
        elif intent == "table_plus_2x2":
            # Top 6-row academic comparison table + bottom 2x2 numbered core scientific questions
            top_h = ch * 0.54
            _render_tracked(blocks[0], x0, y0, cw, top_h, horizontal_points=True)
            sep_y = y0 + top_h + 0.08
            _add_rule(slide, x0, sep_y, cw, 0.008, tokens.border)
            bot_y = sep_y + 0.12
            bot_h = max(1.6, (y0 + ch) - bot_y)
            q_items = blocks[1].items[:4] if len(blocks) >= 2 else []
            gap_x, gap_y = 0.26, 0.16
            card_w = (cw - gap_x) / 2.0
            card_h = (bot_h - gap_y) / 2.0
            for idx, it in enumerate(q_items):
                r_i, c_i = divmod(idx, 2)
                cx = x0 + c_i * (card_w + gap_x)
                cy = bot_y + r_i * (card_h + gap_y)
                _add_soft_band(slide, cx, cy, card_w, card_h, tokens.surface)
                _add_rule(slide, cx, cy, card_w, 0.008, tokens.border)
                _add_rule(slide, cx, cy + card_h, card_w, 0.008, tokens.border)
                _add_rule(slide, cx, cy, 0.045, card_h + 0.008, tokens.primary)
                if isinstance(it, dict):
                    qt = str(it.get("claim") or it.get("title") or "")
                    qd = str(it.get("detail") or it.get("text") or "")
                else:
                    qt, qd = "", str(it)
                q_title_pt, q_body_pt = (14.0, 13.0) if univ_mode else (11.0, 10.4)
                if qt:
                    _add_rich_textbox(
                        slide, cx + 0.16, cy + 0.08, card_w - 0.26, 0.30, qt, omml_map,
                        size_pt=q_title_pt, color=tokens.primary, ea_font=tokens.heading_font, latin_font=tokens.latin_heading_font, bold=True,
                    )
                if qd:
                    _add_rich_textbox(
                        slide, cx + 0.16, cy + 0.42, card_w - 0.26, max(0.45, card_h - 0.48), qd, omml_map,
                        size_pt=q_body_pt, color=tokens.fg, ea_font=tokens.body_font, latin_font=tokens.latin_body_font, line_spacing=1.16,
                    )
        elif intent == "visual_top_columns_bottom":
            # Adapt split ratio when bottom block is a multi-row table so table NEVER clips into the footer!
            has_bottom_table = blocks[1].type == "table"
            if not has_bottom_table and blocks[1].type == "key_points" and univ_mode:
                # Size the bottom strip from its text (columns of points at >= 13 pt), give the figure everything else.
                items_b = blocks[1].items[:4]
                n_cols_b = max(1, min(4, len(items_b)))
                gap_b = 0.30 if n_cols_b >= 4 else 0.42
                col_w_b = (cw - gap_b * (n_cols_b - 1)) / n_cols_b
                lead_pt_b = 14.0 if n_cols_b >= 4 else 14.5
                det_pt_b = 13.0 if n_cols_b >= 4 else 14.0
                need = 0.0
                for it in items_b:
                    lead_t = str(it.get("claim", "")) if isinstance(it, dict) else ""
                    det_t = str(it.get("detail", "")) if isinstance(it, dict) else str(it)
                    lh = max(1, _estimate_wrapped_lines(lead_t, col_w_b, lead_pt_b * 1.05)) * lead_pt_b * 1.22 / 72.0 + 0.10
                    dh = _estimate_wrapped_lines(det_t, col_w_b, det_pt_b * 1.03) * det_pt_b * 1.22 * 1.2 / 72.0
                    need = max(need, lh + dh)
                bot_need = need + 0.10
                ar_top = _static_visual_aspect(blocks[0]) or 2.4
                top_h = min(cw / ar_top, max(ch * 0.50, ch - bot_need - 0.30))
            else:
                top_h = ch * (0.50 if has_bottom_table else 0.66)
            _render_tracked(blocks[0], x0, y0, cw, top_h, img_valign="top")
            sep_y = y0 + top_h + (0.08 if has_bottom_table else 0.12)
            _add_rule(slide, x0, sep_y, cw, 0.010, tokens.border)
            bot_y = sep_y + (0.10 if has_bottom_table else 0.16)
            bot_h = (y0 + ch) - bot_y
            _render_tracked(blocks[1], x0, bot_y, cw, bot_h, horizontal_points=True)
        elif intent in {"visual_dominant_split", "table_plus_takeaways"}:
            left_w = cw * 0.62
            gap = 0.44
            right_x = x0 + left_w + gap
            right_w = cw - left_w - gap
            # Optically center left table/visual & right narrative column independently so neither leaves awkward ceiling bunching!
            l_est = min(ch, self._estimate_block_height(blocks[0], left_w, assets_dir, tokens))
            l_off = max(0.0, (ch - l_est) * 0.40) if blocks[0].type == "table" else 0.0
            _render_tracked(blocks[0], x0, y0 + l_off, left_w, ch - l_off)
            # Subtle hairline divider between columns for table_plus_takeaways
            if intent == "table_plus_takeaways":
                _add_rule(slide, x0 + left_w + gap / 2, y0 + 0.10, 0.010, ch - 0.20, tokens.border)
            right_blocks = blocks[1:]
            r_total = sum(self._estimate_block_height(b, right_w, assets_dir, tokens) for b in right_blocks) + 0.24 * (len(right_blocks) - 1)
            r_off = max(0.0, (ch - min(ch, r_total)) * 0.40)
            slot_h = (ch - r_off - 0.24 * (len(right_blocks) - 1)) / max(1, len(right_blocks))
            for i, blk in enumerate(right_blocks):
                _render_tracked(blk, right_x, y0 + r_off + i * (slot_h + 0.24), right_w, slot_h)
        elif intent in {"two_column_compare", "code_plus_architecture"}:
            gap = 0.48
            col_w = (cw - gap) / 2.0
            _add_rule(slide, x0 + col_w + gap / 2, y0 + 0.10, 0.010, ch - 0.20, tokens.border)
            l_est = min(ch, self._estimate_block_height(blocks[0], col_w, assets_dir, tokens))
            right_blocks = blocks[1:]
            r_est = sum(self._estimate_block_height(b, col_w, assets_dir, tokens) for b in right_blocks) + 0.22 * (len(right_blocks) - 1)
            if univ_mode:
                # One shared top edge for both columns (independent centring left the two tops at different heights).
                shared = max(0.0, min(0.6, (ch - max(l_est, min(ch, r_est))) * 0.30))
                l_off = r_off = shared
            else:
                l_off = max(0.0, (ch - l_est) * 0.42)
                r_off = max(0.0, (ch - min(ch, r_est)) * 0.42)
            _render_tracked(blocks[0], x0, y0 + l_off, col_w, ch - l_off)

            slot_h = (ch - r_off - 0.22 * (len(right_blocks) - 1)) / max(1, len(right_blocks))
            for i, blk in enumerate(right_blocks):
                _render_tracked(blk, x0 + col_w + gap, y0 + r_off + i * (slot_h + 0.22), col_w, slot_h)
        elif intent == "formula_plus_intuition":
            is_top_visual = blocks[0].type in {"visual_ref", "diagram_spec", "chart_spec"}
            bot_blocks = blocks[1:]
            bot_col_w = cw / max(1, len(bot_blocks))
            bot_est = max(self._estimate_block_height(b, bot_col_w, assets_dir, tokens) for b in bot_blocks)
            if is_top_visual:
                has_thm = any(b.type == "theorem" for b in bot_blocks)
                max_top_ratio = 0.52 if has_thm else 0.56
                top_h = min(ch * max_top_ratio, max(2.1, ch - min(ch * 0.44, bot_est) - 0.24))
                _render_tracked(blocks[0], x0, y0, cw, top_h)
                sep_y = y0 + top_h + 0.08
                _add_rule(slide, x0, sep_y, cw, 0.010, tokens.border)
                bot_y = sep_y + 0.14
                bot_h = max(1.0, (y0 + ch) - bot_y)
            else:
                top_est = min(ch * 0.62, self._estimate_block_height(blocks[0], cw, assets_dir, tokens))
                gap_v = 0.34
                total_est = min(ch, top_est + gap_v + bot_est)
                v_off = max(0.0, (ch - total_est) * 0.42)
                _render_tracked(blocks[0], x0, y0 + v_off, cw, top_est)
                bot_y = y0 + v_off + top_est + gap_v
                bot_h = max(0.9, (y0 + ch) - bot_y)
            if len(bot_blocks) == 1:
                _render_tracked(bot_blocks[0], x0, bot_y, cw, bot_h)
            else:
                gap = 0.40
                col_w = (cw - gap * (len(bot_blocks) - 1)) / len(bot_blocks)
                for i, blk in enumerate(bot_blocks):
                    _render_tracked(blk, x0 + i * (col_w + gap), bot_y, col_w, bot_h)
        elif intent == "metrics_grid":
            top_h = 1.55
            _render_tracked(blocks[0], x0, y0 + 0.08, cw, top_h)
            _add_rule(slide, x0, y0 + top_h + 0.16, cw, 0.010, tokens.border)
            rest = blocks[1:]
            bot_y = y0 + top_h + 0.34
            bot_h = (y0 + ch) - bot_y
            gap = 0.40
            col_w = (cw - gap * (len(rest) - 1)) / max(1, len(rest))
            for i, blk in enumerate(rest):
                _render_tracked(blk, x0 + i * (col_w + gap), bot_y, col_w, bot_h)
        else:
            # Default optically centered 2-column or stacked
            gap = 0.44
            col_w = (cw - gap) / 2.0
            for i, blk in enumerate(blocks[:2]):
                est = min(ch, self._estimate_block_height(blk, col_w, assets_dir, tokens))
                off = max(0.0, (ch - est) * 0.42)
                _render_tracked(blk, x0 + i * (col_w + gap), y0 + off, col_w, ch - off)

        # Optional subtle click-to-reveal Fade animation (keeps block 0 visible on entry; reveals subsequent blocks on click)
        eff_reveal = unit.reveal_mode if unit.reveal_mode != "none" else ir.meta.default_reveal_mode
        if eff_reveal == "by_block" and len(block_shape_groups) >= 2:
            _inject_fade_reveal_timing(slide, block_shape_groups[1:])

    def compile(
        self,
        ir: PresentationIR,
        theme: ThemePack,
        assets_dir: Path,
        out_dir: Path,
    ) -> BuildArtifact:
        out_dir.mkdir(parents=True, exist_ok=True)
        tokens = theme.tokens
        warnings: list[str] = []

        # Single fast batch conversion of ALL display + inline $...$ formulas across the entire deck!
        all_math = _collect_all_deck_math(ir)
        omml_map = batch_latex_to_omml(all_math)

        tpl_path = ir.meta.template_pptx or theme.template_pptx
        if tpl_path and Path(tpl_path).is_file():
            prs = Presentation(str(tpl_path))
            self._clear_template_slides(prs)
        else:
            prs = Presentation()
            if ir.meta.aspect_ratio == "4:3":
                prs.slide_width = Inches(10.0)
                prs.slide_height = Inches(7.5)
            else:
                prs.slide_width = Inches(13.333)
                prs.slide_height = Inches(7.5)
            _apply_theme_xml(prs, tokens)

        w_in = prs.slide_width / 914400.0
        h_in = prs.slide_height / 914400.0
        blank = self._blank_layout(prs)

        sec_map = {sec.id: (idx + 1, sec.title) for idx, sec in enumerate(ir.narrative_arc.sections)}
        total = len(ir.units)

        for idx, unit in enumerate(ir.units, start=1):
            slide = prs.slides.add_slide(blank)
            if unit.role == "cover":
                self._build_cover_slide(slide, unit, ir, tokens, omml_map, w_in, h_in)
            elif unit.role == "section_divider":
                self._build_section_divider(slide, unit, ir, tokens, omml_map, sec_map, w_in, h_in)
            else:
                self._build_content_slide(slide, unit, ir, tokens, omml_map, idx, total, assets_dir, w_in, h_in)

            notes_parts: list[str] = []
            if unit.presentation_script:
                notes_parts.append(unit.presentation_script.strip())
            if unit.transition_cue:
                notes_parts.append(f"【口语串词】{unit.transition_cue.strip()}")
            if unit.speaker_notes:
                notes_parts.append(unit.speaker_notes.strip())
            notes_parts.append(f"[Unit: {unit.id} | Role: {unit.role} | Est: {unit.estimated_seconds}s]")
            if unit.evidence_refs:
                notes_parts.append("Evidence: " + ", ".join(unit.evidence_refs))
            slide.notes_slide.notes_text_frame.text = "\n\n".join(notes_parts)

        # Write PowerPoint-native collapsible Sections (<p14:sectionLst>) grouping contiguous slides by narrative section!
        sec_title_by_id = {sec.id: f"{i:02d} {sec.title}" for i, sec in enumerate(ir.narrative_arc.sections, start=1)}
        grouped_sections: list[tuple[str, list[int]]] = []
        for s_idx, unit in enumerate(ir.units):
            if unit.role == "backup":
                sname = "Backup · Q&A"
            elif unit.section_id and unit.section_id in sec_title_by_id:
                sname = sec_title_by_id[unit.section_id]
            elif unit.role == "cover":
                sname = "00 封面与导览" if ir.meta.language == "zh-CN" else "00 Cover & Overview"
            elif unit.role == "closing":
                sname = "结语与致谢" if ir.meta.language == "zh-CN" else "Closing"
            else:
                sname = grouped_sections[-1][0] if grouped_sections else ("正文" if ir.meta.language == "zh-CN" else "Main")
            if grouped_sections and grouped_sections[-1][0] == sname:
                grouped_sections[-1][1].append(s_idx)
            else:
                grouped_sections.append((sname, [s_idx]))
        if len(grouped_sections) >= 2:
            _inject_presentation_sections(prs, grouped_sections)

        out_pptx = out_dir / f"{ir.deck_id}.pptx"
        locked_fallback = False
        try:
            prs.save(str(out_pptx))
        except PermissionError:
            # On Windows, user may still have the previous version open in PowerPoint; write cleanly to _v2/_v3 instead of failing.
            locked_fallback = True
            for ver in range(2, 100):
                cand = out_dir / f"{ir.deck_id}_v{ver}.pptx"
                try:
                    prs.save(str(cand))
                    warnings.append(f"'{out_pptx.name}' is currently locked by another process (e.g. PowerPoint); saved updated deck to '{cand.name}'.")
                    out_pptx = cand
                    break
                except PermissionError:
                    continue
            else:
                raise
        return BuildArtifact(
            target="pptx",
            output_path=str(out_pptx),
            slide_count=len(prs.slides),
            warnings=warnings,
            metadata={
                "width_in": round(w_in, 3),
                "height_in": round(h_in, 3),
                "theme_id": theme.id,
                "omml_equations_converted": len(omml_map),
                "locked_fallback": locked_fallback,
            },
        )
