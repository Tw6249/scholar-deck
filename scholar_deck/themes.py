"""Editorial Academic Theme Packs with automatic installed-font pairing (CJK Serif Display + Modern Sans Body + Mono), WCAG AA verification, and template extraction."""
from __future__ import annotations

import json
import zipfile
from functools import lru_cache
from pathlib import Path

import defusedxml.ElementTree as ET
import matplotlib.font_manager as fm
from pptx import Presentation

from .models import TemplateLayoutInfo, TemplateLayoutSlot, TemplateSchema, ThemePack, ThemeTokens


@lru_cache(maxsize=1)
def resolve_editorial_fonts() -> dict[str, str]:
    """Probes locally installed static (non-VF-thin) system fonts for reliable PowerPoint + Typst editorial pairing."""
    # Map family name -> list of (weight, filename_lower) so we skip Variable Font thin-axis collisions in PowerPoint 16.0
    by_family: dict[str, list[tuple[int, str]]] = {}
    for f in fm.fontManager.ttflist:
        by_family.setdefault(f.name, []).append((int(getattr(f, "weight", 400) or 400), str(f.fname).lower()))

    def _is_pptx_safe(name: str) -> bool:
        entries = by_family.get(name)
        if not entries:
            return False
        # PowerPoint GDI/DirectWrite renders CJK Variable Fonts (-vf.ttf) whose default axis is < 350 as ultra-thin Hairline!
        has_thin_vf = any(("vf" in fn and wt < 350) for wt, fn in entries)
        return not has_thin_vf

    def _pick(candidates: list[str], fallback: str) -> str:
        for c in candidates:
            if _is_pptx_safe(c):
                return c
        for c in candidates:
            if c in by_family:
                return c
        return fallback

    return {
        "cjk_serif": _pick(
            ["STZhongsong", "Source Han Serif SC", "Noto Serif SC", "STSong", "SimSun"],
            "STZhongsong",
        ),
        "cjk_sans": _pick(
            ["DengXian", "Noto Sans SC Medium", "Source Han Sans CN", "Noto Sans SC", "Microsoft YaHei"],
            "DengXian",
        ),
        "latin_serif": _pick(
            ["Georgia", "Palatino Linotype", "Cambria", "Garamond", "Times New Roman"],
            "Georgia",
        ),
        "latin_sans": _pick(
            ["Segoe UI", "Bahnschrift", "Calibri", "Arial"],
            "Segoe UI",
        ),
        "mono": _pick(
            ["Cascadia Mono", "Cascadia Code", "Consolas", "Courier New"],
            "Consolas",
        ),
    }


def _make_editorial_themes() -> dict[str, ThemePack]:
    f = resolve_editorial_fonts()
    return {
        "pure-white-academic": ThemePack(
            id="pure-white-academic",
            name="Pure White Academic (纯白科研极简 · 零底色无缝配图)",
            description="100% pure crisp white (#FFFFFF) canvas with cool slate hairlines, institutional deep blue (#004080), and restrained crimson accent — zero yellowish/cream tint so thesis TikZ/PGF white-background figures blend invisibly.",
            tokens=ThemeTokens(
                bg="FFFFFF",
                surface="F6F8FA",
                border="D8DEE6",
                fg="111827",
                muted="374151",
                subtle="6B7280",
                primary="004080",
                primary_soft="EFF5FB",
                accent="B91C1C",
                accent_soft="EFF5FB",
                ok="0F6E56",
                warn="B45309",
                danger="991B1B",
                chart_palette=["004080", "B91C1C", "0F6E56", "4F46E5", "0E7490", "64748B"],
                heading_font=f["cjk_serif"],
                body_font=f["cjk_sans"],
                latin_heading_font=f["latin_serif"],
                latin_body_font=f["latin_sans"],
                mono_font=f["mono"],
                dark_mode=False,
            ),
            recommended_genres=["phd-defense", "conference-oral", "lab-meeting", "paper-reading"],
        ),
        "klein-academic": ThemePack(
            id="klein-academic",
            name="Oxford Editorial (牛津学术蓝 · 典雅暖纸中宋)",
            description="Warm archival rag-paper canvas with Oxford navy structural ink, burnt sienna accents, and Serif-Display × Humanist-Sans typography.",
            tokens=ThemeTokens(
                bg="FAF9F6",
                surface="F2F0EB",
                border="D7D3CA",
                fg="111827",
                muted="475569",
                subtle="64748B",
                primary="1B3A70",
                primary_soft="EBF0F8",
                accent="B45309",
                accent_soft="FBF1E4",
                ok="0F6E56",
                warn="A16207",
                danger="991B1B",
                chart_palette=["1B3A70", "B45309", "0F6E56", "5B4B8A", "0E7490", "64748B"],
                heading_font=f["cjk_serif"],
                body_font=f["cjk_sans"],
                latin_heading_font=f["latin_serif"],
                latin_body_font=f["latin_sans"],
                mono_font=f["mono"],
                dark_mode=False,
            ),
            recommended_genres=["phd-defense", "lab-meeting", "tech-rfc"],
        ),
        "cug-defense-blue": ThemePack(
            id="cug-defense-blue",
            name="Chinese Engineering PhD Defense Blue (工科高校纯白深蓝答辩)",
            description="100% pure white (#FFFFFF) canvas paired with classic deep academic blue (#003366) university header bar, cool gray cards, and zero warm/beige tint.",
            tokens=ThemeTokens(
                bg="FFFFFF",
                surface="F4F7FA",
                border="D5DEE8",
                fg="111827",
                muted="334155",
                subtle="64748B",
                primary="003366",
                primary_soft="EAF1F8",
                accent="B91C1C",
                accent_soft="EAF1F8",
                ok="0F6E56",
                warn="B45309",
                danger="B91C1C",
                chart_palette=["003366", "B91C1C", "0F6E56", "1D4ED8", "6D28D9", "64748B"],
                heading_font=f["cjk_sans"],
                body_font=f["cjk_sans"],
                latin_heading_font=f["latin_sans"],
                latin_body_font=f["latin_sans"],
                mono_font=f["mono"],
                dark_mode=False,
            ),
            recommended_genres=["phd-defense", "lab-meeting", "conference-oral"],
        ),
        "tsinghua-plum": ThemePack(
            id="tsinghua-plum",
            name="University Plum Editorial (高校答辩典雅紫)",
            description="Warm rag-paper thesis defense palette with restrained plum anchor, bronze highlight, and editorial serif headings.",
            tokens=ThemeTokens(
                bg="FCFBFD",
                surface="F5F1F8",
                border="DDD3E6",
                fg="1A1324",
                muted="4A3F59",
                subtle="6B5E7A",
                primary="5B1A6E",
                primary_soft="F2E9F5",
                accent="A16207",
                accent_soft="FEF7E6",
                ok="157347",
                warn="A16207",
                danger="991B1B",
                chart_palette=["5B1A6E", "A16207", "0F6E56", "1B3A70", "881337", "64748B"],
                heading_font=f["cjk_serif"],
                body_font=f["cjk_sans"],
                latin_heading_font=f["latin_serif"],
                latin_body_font=f["latin_sans"],
                mono_font=f["mono"],
                dark_mode=False,
            ),
            recommended_genres=["phd-defense"],
        ),
        "nature-slate": ThemePack(
            id="nature-slate",
            name="Nature Paper Slate (期刊松石极简)",
            description="Restrained warm-stone & deep botanical teal palette tailored for Nature/IEEE talks and lab group meetings.",
            tokens=ThemeTokens(
                bg="FAFBF9",
                surface="EFF4F2",
                border="CFDCD8",
                fg="11211E",
                muted="3E5450",
                subtle="5C736E",
                primary="0F5950",
                primary_soft="E6F2F0",
                accent="B45309",
                accent_soft="FDF4E7",
                ok="0F6E56",
                warn="A16207",
                danger="991B1B",
                chart_palette=["0F5950", "B45309", "1B3A70", "6D4C93", "0E7490", "64748B"],
                heading_font=f["cjk_serif"],
                body_font=f["cjk_sans"],
                latin_heading_font=f["latin_serif"],
                latin_body_font=f["latin_sans"],
                mono_font=f["mono"],
                dark_mode=False,
            ),
            recommended_genres=["lab-meeting", "conference-oral"],
        ),
        "mit-crimson": ThemePack(
            id="mit-crimson",
            name="Cardinal Editorial (经典学术绯红)",
            description="Ivory paper canvas with restrained cardinal crimson structural rules and deep charcoal ink.",
            tokens=ThemeTokens(
                bg="FCFBFB",
                surface="F6F1F1",
                border="E2D4D4",
                fg="181314",
                muted="4E4244",
                subtle="6F5F62",
                primary="7F1D1D",
                primary_soft="F9ECEC",
                accent="1D4E89",
                accent_soft="EBF2FA",
                ok="0F6E56",
                warn="A16207",
                danger="991B1B",
                chart_palette=["7F1D1D", "1D4E89", "0F6E56", "B45309", "5B4B8A", "64748B"],
                heading_font=f["cjk_serif"],
                body_font=f["cjk_sans"],
                latin_heading_font=f["latin_serif"],
                latin_body_font=f["latin_sans"],
                mono_font=f["mono"],
                dark_mode=False,
            ),
            recommended_genres=["phd-defense", "conference-oral"],
        ),
        "dark-keynote": ThemePack(
            id="dark-keynote",
            name="Obsidian Oral (暗色顶会剧场)",
            description="Low-glare charcoal auditorium canvas with luminous periwinkle & warm amber emphasis for conference keynotes.",
            tokens=ThemeTokens(
                bg="0E1320",
                surface="161E31",
                border="2A3654",
                fg="F3F6FC",
                muted="B4C0D9",
                subtle="8697B8",
                primary="7CA0FF",
                primary_soft="1D2842",
                accent="F59E0B",
                accent_soft="2D2417",
                ok="34D399",
                warn="FBBF24",
                danger="F87171",
                chart_palette=["7CA0FF", "F59E0B", "34D399", "C084FC", "22D3EE", "94A3B8"],
                heading_font=f["cjk_serif"],
                body_font=f["cjk_sans"],
                latin_heading_font=f["latin_serif"],
                latin_body_font=f["latin_sans"],
                mono_font=f["mono"],
                dark_mode=True,
            ),
            recommended_genres=["conference-oral", "tech-rfc"],
        ),
    }


BUILTIN_THEMES: dict[str, ThemePack] = _make_editorial_themes()


def hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    s = hex_color.strip().lstrip("#")
    if len(s) != 6:
        return (17, 24, 39)
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def relative_luminance(hex_color: str) -> float:
    r, g, b = hex_to_rgb(hex_color)

    def _chan(c: int) -> float:
        v = c / 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4

    return 0.2126 * _chan(r) + 0.7152 * _chan(g) + 0.0722 * _chan(b)


def contrast_ratio(hex1: str, hex2: str) -> float:
    l1 = relative_luminance(hex1)
    l2 = relative_luminance(hex2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def load_user_theme_packs(packs_root: Path | None = None) -> dict[str, ThemePack]:
    """Loads custom declarative ThemePacks from ~/.scholar-deck/packs/*/theme.json (Port 5 upgrade path)."""
    root = packs_root or (Path.home() / ".scholar-deck" / "packs")
    packs: dict[str, ThemePack] = {}
    if not root.is_dir():
        return packs
    for child in sorted(root.iterdir()):
        if not child.is_dir():
            continue
        theme_json = child / "theme.json"
        if not theme_json.is_file():
            continue
        try:
            raw = json.loads(theme_json.read_text(encoding="utf-8"))
            if not raw.get("template_pptx"):
                for cand in ("master.potx", "template.pptx", "master.pptx"):
                    p = child / cand
                    if p.is_file():
                        raw["template_pptx"] = str(p)
                        break
            pack = ThemePack.model_validate(raw)
            packs[pack.id] = pack
        except Exception:
            continue
    return packs


def _extract_theme_xml_colors(pptx_path: Path) -> dict[str, str]:
    colors: dict[str, str] = {}
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            theme_names = [n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")]
            if not theme_names:
                return colors
            root = ET.fromstring(zf.read(theme_names[0]))
            ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            clr_scheme = root.find(".//a:clrScheme", ns)
            if clr_scheme is not None:
                for child in clr_scheme:
                    tag = child.tag.split("}")[-1]
                    srgb = child.find("a:srgbClr", ns)
                    sys_clr = child.find("a:sysClr", ns)
                    if srgb is not None and srgb.attrib.get("val"):
                        colors[tag] = srgb.attrib["val"].upper()
                    elif sys_clr is not None and sys_clr.attrib.get("lastClr"):
                        colors[tag] = sys_clr.attrib["lastClr"].upper()
            font_scheme = root.find(".//a:fontScheme", ns)
            if font_scheme is not None:
                mj = font_scheme.find(".//a:majorFont/a:latin", ns)
                mn = font_scheme.find(".//a:minorFont/a:latin", ns)
                if mj is not None and mj.attrib.get("typeface"):
                    colors["_major_font"] = mj.attrib["typeface"]
                if mn is not None and mn.attrib.get("typeface"):
                    colors["_minor_font"] = mn.attrib["typeface"]
    except Exception:
        pass
    return colors


def _guess_layout_role(name: str, placeholders: list[TemplateLayoutSlot]) -> str:
    low = name.lower()
    if "title slide" in low or "封面" in low or low == "title":
        return "cover"
    if "section" in low or "章节" in low or "过渡" in low:
        return "section_divider"
    if "blank" in low or "空白" in low:
        return "blank"
    if "two content" in low or "comparison" in low or "双栏" in low:
        return "two_column"
    if "title only" in low or "仅标题" in low:
        return "title_only"
    if any(p.ph_type == "TITLE" for p in placeholders) and len(placeholders) == 1:
        return "title_only"
    return "content"


def extract_template_schema(template_path: Path) -> TemplateSchema:
    """Analyzes a university/lab .pptx or .potx deck to extract its visual theme & layout schema (PPTAgent pattern)."""
    p = Path(template_path).expanduser().resolve()
    if not p.is_file():
        raise FileNotFoundError(f"Template not found: {p}")

    prs = Presentation(str(p))
    width_in = round(prs.slide_width / 914400.0, 3)
    height_in = round(prs.slide_height / 914400.0, 3)
    f = resolve_editorial_fonts()

    xml_colors = _extract_theme_xml_colors(p)
    bg = xml_colors.get("lt1", "FAFBFC")
    fg = xml_colors.get("dk1", "111827")
    primary = xml_colors.get("accent1", "1B3A70")
    accent = xml_colors.get("accent2", "B45309")
    chart_palette = [
        xml_colors.get(k, d)
        for k, d in [
            ("accent1", primary),
            ("accent2", accent),
            ("accent3", "0F6E56"),
            ("accent4", "5B4B8A"),
            ("accent5", "0E7490"),
            ("accent6", "64748B"),
        ]
    ]
    dark = relative_luminance(bg) < 0.25
    tokens = ThemeTokens(
        bg=bg,
        surface=xml_colors.get("lt2", "161E31" if dark else "F0F3F8"),
        fg=fg,
        muted=xml_colors.get("dk2", "B4C0D9" if dark else "475569"),
        primary=primary,
        accent=accent,
        chart_palette=chart_palette,
        heading_font=f["cjk_serif"],
        body_font=f["cjk_sans"],
        latin_heading_font=xml_colors.get("_major_font", f["latin_serif"]),
        latin_body_font=xml_colors.get("_minor_font", f["latin_sans"]),
        mono_font=f["mono"],
        dark_mode=dark,
    )

    layouts: list[TemplateLayoutInfo] = []
    for idx, layout in enumerate(prs.slide_layouts):
        slots: list[TemplateLayoutSlot] = []
        for ph in layout.placeholders:
            try:
                ph_type = str(ph.placeholder_format.type).split("(")[0].strip()
                slots.append(
                    TemplateLayoutSlot(
                        idx=int(ph.placeholder_format.idx),
                        name=ph.name or f"ph-{ph.placeholder_format.idx}",
                        ph_type=ph_type,
                        left_in=round(ph.left / 914400.0, 2),
                        top_in=round(ph.top / 914400.0, 2),
                        width_in=round(ph.width / 914400.0, 2),
                        height_in=round(ph.height / 914400.0, 2),
                    )
                )
            except Exception:
                continue
        layouts.append(
            TemplateLayoutInfo(
                index=idx,
                name=layout.name or f"Layout {idx}",
                role_guess=_guess_layout_role(layout.name or "", slots),
                placeholders=slots,
            )
        )

    return TemplateSchema(
        source_path=str(p),
        slide_width_in=width_in,
        slide_height_in=height_in,
        extracted_tokens=tokens,
        layouts=layouts,
        existing_slide_count=len(prs.slides),
    )
