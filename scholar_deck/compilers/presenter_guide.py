"""Companion Presenter's Guide Compiler (target='guide'): produces BOTH <deck_id>_guide.md and editorial A4 <deck_id>_guide.pdf.

Designed so a presenter who has NEVER read the underlying paper or codebase before can read this companion playbook
and confidently deliver the entire talk:
- Part 1: Macro Storyline, Logic Arc & Time-Budget Pacing Map
- Part 2: Zero-Prerequisite Concept & Symbol Glossary
- Part 3: Slide-by-Slide Verbatim Oral Script + Deep Knowledge Walkthrough + Delivery & Transition Cues
- Part 4: Deliberate Omissions (Drop List — what NOT to ramble on)
- Part 5: Anticipated Tough Q&A Playbook
"""
from __future__ import annotations

import os
import re
from pathlib import Path

import pymupdf as fitz

from .typst_runtime import compile_typst_file, typst_available

from ..models import BuildArtifact, ContentBlock, PresentationIR, PresentationUnit, ThemePack, ThemeTokens
from ..visuals import MatplotlibChartGenerator, VectorDiagramGenerator
from ..visuals.math_engine import ensure_math_wrapped
from .typst_touying import _typ_escape, _typ_rich, _typ_str, latex_to_typst_math


def _typ_rich_md(text: str) -> str:
    """Converts mixed Markdown (**bold**, `code`) + inline $...$ LaTeX into native Typst markup."""
    s = str(text or "")
    # Split around **bold** segments while preserving inline $...$ math inside and outside
    tokens = re.split(r"(\*\*[^*\n]+?\*\*|`[^`\n]+?`)", s)
    out: list[str] = []
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            out.append(f"#strong[{_typ_rich(tok[2:-2])}]")
        elif tok.startswith("`") and tok.endswith("`") and len(tok) > 2:
            out.append(f'`{tok[1:-1].replace("`", "")}`')
        else:
            out.append(_typ_rich(tok))
    return "".join(out)


def _typ_paragraphs(text: str) -> str:
    """Converts multi-line / bulleted prose (with **bold**, `code`, and inline $...$ LaTeX) into clean Typst paragraphs."""
    raw = str(text or "").strip()
    if not raw:
        return ""
    blocks = re.split(r"\n\s*\n", raw)
    out: list[str] = []
    for blk in blocks:
        lines = [ln.strip() for ln in blk.splitlines() if ln.strip()]
        if not lines:
            continue
        rendered_lines: list[str] = []
        for ln in lines:
            if ln.startswith("- ") or ln.startswith("• "):
                rendered_lines.append(f"- {_typ_rich_md(ln[2:].strip())}")
            elif re.match(r"^\d+\.\s+", ln):
                body = re.sub(r"^\d+\.\s+", "", ln)
                rendered_lines.append(f"+ {_typ_rich_md(body)}")
            else:
                rendered_lines.append(_typ_rich_md(ln))
        out.append("\n".join(rendered_lines))
    return "\n\n".join(out)


def _auto_knowledge_notes(unit: PresentationUnit) -> str:
    """Synthesizes clean knowledge-detail bullets from slide blocks whenever explicit knowledge_deep_dive is omitted."""
    parts: list[str] = []
    for b in unit.blocks:
        if b.type == "formula":
            if b.highlight_terms:
                terms_s = "；".join(
                    f"{ensure_math_wrapped(k)}（{v}）" for k, v in b.highlight_terms.items()
                )
                parts.append(f"- **核心公式符号拆解**：{terms_s}")
        elif b.type == "theorem":
            lbl = b.env_label or b.title or b.env_kind
            pieces = [f"- **{lbl}**：{b.body}"]
            if b.proof_sketch:
                pieces.append(f"- **证明思路**：{b.proof_sketch}")
            parts.extend(pieces)
        elif b.type == "algorithm" and b.steps:
            parts.append(f"- **{b.title or 'Algorithm'}**：" + " → ".join(b.steps[:6]))
        elif b.type in {"callout", "quote"} and b.body:
            lead = f"**{b.title}**：" if b.title else ""
            parts.append(f"- {lead}{b.body}")
        elif b.type == "key_points":
            for it in b.items[:5]:
                if isinstance(it, dict):
                    c = str(it.get("claim") or it.get("title") or "")
                    d = str(it.get("detail") or it.get("text") or "")
                    if c or d:
                        parts.append(f"- **{c}**：{d}" if c else f"- {d}")
                else:
                    parts.append(f"- {it}")
        elif b.type == "metric_callouts":
            m_items = [
                f"{it.get('label', '')} = {it.get('value', '')}（{it.get('delta', '')}）"
                for it in b.items
                if isinstance(it, dict)
            ]
            if m_items:
                parts.append("- **关键量化指标**：" + "；".join(m_items))
    return "\n".join(parts)


class PresenterGuideCompiler:
    """Port 3 implementation: Compiles PresentationIR -> Companion Presenter Playbook (.md + A4 Editorial .pdf)."""

    target_id = "guide"
    ir_min_version = "1.0"

    def __init__(self) -> None:
        self._chart_gen = MatplotlibChartGenerator()
        self._diagram_gen = VectorDiagramGenerator()

    def _resolve_asset(self, block: ContentBlock, tokens: ThemeTokens, assets_dir: Path) -> Path | None:
        if block.type == "visual_ref" and block.asset_path:
            p = Path(block.asset_path)
            if not p.is_absolute():
                cand = assets_dir / block.asset_path
                if cand.is_file():
                    p = cand
            if not p.is_file():
                return None
            if block.media_type == "video" or p.suffix.lower() in {".mp4", ".mov", ".webm", ".avi", ".mkv"}:
                if block.poster_frame_path:
                    pp = Path(block.poster_frame_path)
                    if not pp.is_absolute():
                        pp = assets_dir / block.poster_frame_path
                    return pp if pp.is_file() else None
                return None
            return p
        if block.type == "chart_spec" and block.spec:
            asset = self._chart_gen.render(block.spec, tokens, assets_dir / "generated")
            return Path(asset.png_path)
        if block.type == "diagram_spec" and block.spec:
            asset = self._diagram_gen.render(block.spec, tokens, assets_dir / "generated")
            return Path(asset.png_path)
        return None

    def _copy_asset(self, img_path: Path, out_dir: Path) -> str:
        sub = out_dir / "_guide_assets"
        sub.mkdir(parents=True, exist_ok=True)
        dest = sub / img_path.name
        if img_path.resolve() != dest.resolve():
            dest.write_bytes(img_path.read_bytes())
        return f"_guide_assets/{img_path.name}"

    def _build_markdown(
        self,
        ir: PresentationIR,
        tokens: ThemeTokens,
        assets_dir: Path,
        out_dir: Path,
    ) -> str:
        sec_title_map = {s.id: (i + 1, s.title) for i, s in enumerate(ir.narrative_arc.sections)}
        main_count = sum(1 for u in ir.units if u.role != "backup")
        backup_count = sum(1 for u in ir.units if u.role == "backup")
        est_min = ir.total_main_seconds() / 60.0

        md: list[str] = [
            f"# 《{ir.meta.title}》汇报思路与知识精讲手册",
            "",
        ]
        if ir.meta.subtitle:
            md.append(f"> *{ir.meta.subtitle}*")
            md.append("")

        md += [
            "> **使用说明**：本手册为配套 PPT 的零基础汇报指南，涵盖**全篇叙事逻辑、前置概念速查、逐页上台口语讲稿、公式/图表背后知识精讲**以及**高频 Q&A 应对预案**。即使此前未精读原论文或代码，通读一遍即可直接上台流畅汇报。",
            "",
            "| 汇报属性 | 详情 |",
            "|---|---|",
            f"| **作者与机构** | {', '.join(ir.meta.authors) or '—'}{(' · ' + ir.meta.affiliation) if ir.meta.affiliation else ''} |",
            f"| **出处 / 场合** | {ir.meta.venue_or_date or ir.meta.genre} |",
            f"| **页数与时长** | 共 {len(ir.units)} 页（主报告 {main_count} 页 + 备选 {backup_count} 页） · 预计 {est_min:.1f} min（预算 {ir.meta.duration_minutes:.0f} min） |",
            f"| **目标听众** | {ir.meta.audience} |",
            "",
        ]

        if ir.narrative_arc.central_question:
            md += [
                "## 一、核心科学问题与全篇演讲思路",
                "",
                f"**核心科学问题（Central RQ）**：{ir.narrative_arc.central_question}",
                "",
            ]
        else:
            md += ["## 一、全篇演讲思路与节奏地图", ""]

        if ir.narrative_arc.thesis_statement:
            md += [f"**一句话总论点（Thesis）**：{ir.narrative_arc.thesis_statement}", ""]

        if ir.narrative_arc.storyline_overview:
            md += ["### 全局叙事逻辑与控场策略", "", ir.narrative_arc.storyline_overview.strip(), ""]

        if ir.narrative_arc.core_contributions:
            n_c = len(ir.narrative_arc.core_contributions)
            cn = "一二三四五六七八九十"[n_c - 1] if 1 <= n_c <= 10 else str(n_c)
            md += [f"### 听众离场时最应记住的{cn}项核心贡献", ""]
            for i, c in enumerate(ir.narrative_arc.core_contributions, start=1):
                md.append(f"{i}. {c}")
            md.append("")

        if ir.narrative_arc.sections:
            md += [
                "### 章节时间分配与节奏表",
                "",
                "| 章节 | 涵盖页码 | 预计用时 | 叙事推进目标 |",
                "|---|---|---|---|",
            ]
            for s_i, sec in enumerate(ir.narrative_arc.sections, start=1):
                sec_indices = [
                    idx for idx, u in enumerate(ir.units, start=1) if u.section_id == sec.id and u.role != "backup"
                ]
                if sec_indices:
                    rng_s = f"P{sec_indices[0]:02d}–P{sec_indices[-1]:02d}" if len(sec_indices) > 1 else f"P{sec_indices[0]:02d}"
                    sec_secs = sum(ir.units[idx - 1].estimated_seconds for idx in sec_indices)
                    goal_txt = ir.units[sec_indices[-1] - 1].assertion
                else:
                    rng_s, sec_secs, goal_txt = "—", int(sec.time_budget_min * 60), "—"
                md.append(f"| **{s_i:02d}. {sec.title}** | {rng_s} | {sec_secs / 60.0:.1f} min（预算 {sec.time_budget_min:.1f} min） | {goal_txt} |")
            md.append("")

        # Part 2: Zero-Prerequisite Glossary
        if ir.narrative_arc.prerequisite_glossary:
            md += [
                "## 二、零基础前置概念与符号速查（上台前 3 分钟必读）",
                "",
                "| 核心概念 | 符号 | 一句话直觉 | 严谨含义与在本文中的作用 |",
                "|---|---|---|---|",
            ]
            for g in ir.narrative_arc.prerequisite_glossary:
                sym = g.symbol or "—"
                md.append(f"| **{g.term}** | {sym} | {g.intuition} | {g.formal_def or '—'} |")
            md.append("")

        # Part 3: Slide-by-Slide Deep Walkthrough
        md += ["## 三、逐页汇报思路、口语讲稿与知识细节精讲", ""]
        for idx, u in enumerate(ir.units, start=1):
            role_tag = "【备选 Q&A】" if u.role == "backup" else ("【封面】" if u.role == "cover" else ("【章节过渡】" if u.role == "section_divider" else ""))
            sec_meta = sec_title_map.get(u.section_id)
            sec_str = f" · 第 {sec_meta[0]:02d} 章 {sec_meta[1]}" if sec_meta else ""
            md.append(f"### 第 {idx:02d} 页 {role_tag}｜{u.assertion}")
            md.append(f"- **节奏与定位**：预计 `{u.estimated_seconds}s`{sec_str} · 页面职责 `{u.page_job}`")
            if u.question_hook:
                md.append(f"- **逻辑引子（为什么讲这一页）**：{u.question_hook}")
            if u.subtitle:
                md.append(f"- **副标题 / 导语**：{u.subtitle}")
            md.append("")

            # Slide formulas, tables, visuals snapshot in Markdown
            for b in u.blocks:
                if b.type == "formula" and b.latex:
                    tag_s = f" `{b.equation_tag}`" if b.equation_tag else ""
                    md.append(f"**核心公式**{tag_s}：")
                    md.append("")
                    md.append("$$")
                    md.append(b.latex.strip().strip("$").strip())
                    md.append("$$")
                    md.append("")
                    if b.highlight_terms:
                        for k, v in b.highlight_terms.items():
                            md.append(f"- {ensure_math_wrapped(k)}：{v}")
                        md.append("")
                elif b.type == "theorem":
                    lbl = b.env_label or b.title or b.env_kind
                    md.append(f"> **{lbl}**")
                    if b.body:
                        md.append(f"> {b.body}")
                    if b.latex:
                        md.append(">")
                        md.append("> $$")
                        md.append(f"> {b.latex.strip().strip('$').strip()}")
                        md.append("> $$")
                    if b.proof_sketch:
                        md.append(f"> *Note*: {b.proof_sketch.rstrip(' □')}" + (" □" if b.show_qed else ""))
                    md.append("")
                elif b.type == "algorithm":
                    md.append(f"**{b.title or 'Algorithm 1'}**")
                    if b.algo_inputs:
                        md.append(f"- **Input**: {b.algo_inputs}")
                    if b.algo_outputs:
                        md.append(f"- **Output**: {b.algo_outputs}")
                    for s_i, st in enumerate(b.steps, start=1):
                        md.append(f"{s_i}. {st}")
                    md.append("")
                elif b.type == "table" and b.headers:
                    if b.title:
                        md.append(f"**表格｜{b.title}**")
                        md.append("")
                    md.append("| " + " | ".join(b.headers) + " |")
                    md.append("| " + " | ".join(["---"] * len(b.headers)) + " |")
                    for r in b.rows:
                        md.append("| " + " | ".join(r) + " |")
                    md.append("")
                elif b.type == "code" and b.code:
                    ref_s = f"（`{b.source_ref}`）" if b.source_ref else ""
                    md.append(f"**核心代码实现**{ref_s}：")
                    md.append("")
                    md.append(f"```{b.language or 'python'}")
                    md.append(b.code.strip())
                    md.append("```")
                    md.append("")
                elif b.type == "theorem":
                    is_sec = b.env_kind in {"Assumption", "Remark"}
                    scol = "sd-accent" if is_sec else "sd-primary"
                    lbl = _typ_rich(b.env_label or b.title or b.env_kind)
                    th_lines = [f'#text(font: sd-head, size: 9.8pt, weight: "bold", fill: {scol})[{lbl}]']
                    if b.body:
                        p_typ = "\n#v(3pt)\n".join(
                            f'#text(size: 9.3pt, fill: sd-fg)[{_typ_rich(ln.strip())}]'
                            for ln in b.body.strip().split("\n")
                            if ln.strip()
                        )
                        th_lines.append(f'#v(3pt)\n{p_typ}')
                    if b.latex:
                        tm = latex_to_typst_math(b.latex)
                        tag_c = f'#text(font: sd-head, size: 8.2pt, style: "italic", fill: sd-subtle)[{_typ_escape(b.equation_tag)}]' if b.equation_tag else ""
                        if b.equation_tag:
                            th_lines.append(f'#v(4pt)\n#grid(columns: (1fr, auto), align: (center + horizon, right + horizon), [$ {tm} $], [{tag_c}])')
                        else:
                            th_lines.append(f'#v(4pt)\n#align(center)[$ {tm} $]')
                    if b.proof_sketch:
                        qed_s = " #h(1fr) $square$" if b.show_qed else ""
                        th_lines.append(f'#v(4pt)\n#line(length: 100%, stroke: 0.4pt + sd-border)\n#v(2pt)\n#text(size: 8.8pt, fill: sd-muted)[{_typ_rich(b.proof_sketch.rstrip(" □"))}{qed_s}]')
                    parts.append(
                        f'#block(width: 100%, breakable: false, inset: (x: 10pt, y: 7pt), fill: sd-surface, stroke: (left: 2.4pt + {scol}, top: 0.4pt + sd-border, bottom: 0.4pt + sd-border))[\n'
                        + "\n".join(th_lines) + "\n]"
                    )
                elif b.type == "algorithm":
                    al_lines = [
                        f'#block(width: 100%, breakable: false, inset: (y: 5pt), stroke: (top: 1.2pt + sd-fg, bottom: 1.2pt + sd-fg))[',
                        f'  #text(font: sd-head, size: 9.5pt, weight: "bold", fill: sd-fg)[{_typ_rich(b.title or "Algorithm 1")}]',
                        '  #v(2pt) #line(length: 100%, stroke: 0.65pt + sd-fg) #v(3pt)',
                    ]
                    if b.algo_inputs:
                        al_lines.append(f'  #text(size: 8.6pt, fill: sd-muted)[*Input:* {_typ_rich(b.algo_inputs)}] #linebreak()')
                    if b.algo_outputs:
                        al_lines.append(f'  #text(size: 8.6pt, fill: sd-muted)[*Output:* {_typ_rich(b.algo_outputs)}] #linebreak()')
                    for s_i, st in enumerate(b.steps[:14], start=1):
                        al_lines.append(f'  #block(below: 2.5pt)[#text(font: sd-mono, size: 8pt, fill: sd-subtle)[{s_i:2d}:] #h(5pt) #text(size: 8.9pt, fill: sd-fg)[{_typ_rich(st)}]]')
                    al_lines.append(']')
                    parts.append("\n".join(al_lines))
                elif b.type in {"visual_ref", "chart_spec", "diagram_spec"}:
                    p = self._resolve_asset(b, tokens, assets_dir)
                    if p and p.is_file():
                        rel = self._copy_asset(p, out_dir)
                        md.append(f"![{b.caption or f'Slide {idx} Visual'}]({rel})")
                        if b.caption:
                            md.append(f"*{b.caption}*")
                        md.append("")

            script = (u.presentation_script or u.speaker_notes).strip()
            if script:
                md += ["#### 直接上台口语讲稿", ""]
                for para in re.split(r"\n\s*\n", script):
                    md.append(f"> {para.strip()}")
                    md.append(">")
                if md[-1] == ">":
                    md.pop()
                md.append("")

            deep = u.knowledge_deep_dive.strip() or _auto_knowledge_notes(u)
            if deep:
                md += ["#### 知识细节与原理精讲（讲透背后逻辑）", "", deep, ""]

            tips_lines: list[str] = []
            if u.delivery_tips:
                tips_lines.append(f"- **讲台动作与强调点**：{u.delivery_tips}")
            if u.transition_cue:
                tips_lines.append(f"- **下一页自然过渡语**：{u.transition_cue}")
            if u.footnote_citations:
                tips_lines.append(f"- **本页涉及文献**：{'；'.join(u.footnote_citations)}")
            if tips_lines:
                md += ["#### 控场与衔接提示", ""] + tips_lines + [""]

            md.append("---")
            md.append("")

        # Part 4: Drop List
        if ir.narrative_arc.drop_list:
            md += [
                "## 四、刻意舍弃与备选策略（避免上台跑偏）",
                "",
                "| 刻意移出/精简的内容 | 处理策略 | 为什么不放主报告 |",
                "|---|---|---|",
            ]
            for d in ir.narrative_arc.drop_list:
                md.append(f"| **{d.item}** | `{d.action}` | {d.reason} |")
            md.append("")

        # Part 5: Anticipated Q&A Playbook
        if ir.narrative_arc.anticipated_qa:
            md += ["## 五、高频尖锐 Q&A 应对预案", ""]
            for i, qa in enumerate(ir.narrative_arc.anticipated_qa, start=1):
                ref_s = f"（可翻至 `{qa.reference_slide}`）" if qa.reference_slide else ""
                md.append(f"### Q{i}. {qa.question} {ref_s}".strip())
                md.append("")
                md.append(f"- **10 秒核心答复**：{qa.short_answer}")
                if qa.deep_explanation:
                    md.append(f"- **深度追问展开**：{qa.deep_explanation}")
                md.append("")

        return "\n".join(md).strip() + "\n"

    def _build_typst_source(
        self,
        ir: PresentationIR,
        tokens: ThemeTokens,
        assets_dir: Path,
        out_dir: Path,
    ) -> str:
        head_fonts = f'("{tokens.latin_heading_font}", "Noto Serif SC", "{tokens.heading_font}", "STZhongsong", "Georgia")'
        body_fonts = f'("{tokens.latin_body_font}", "Noto Sans SC", "{tokens.body_font}", "DengXian", "Segoe UI", "DejaVu Sans")'
        mono_fonts = f'("{tokens.mono_font}", "Cascadia Mono", "Consolas", "Noto Sans SC")'

        sec_title_map = {s.id: (i + 1, s.title) for i, s in enumerate(ir.narrative_arc.sections)}
        main_count = sum(1 for u in ir.units if u.role != "backup")
        backup_count = sum(1 for u in ir.units if u.role == "backup")
        est_min = ir.total_main_seconds() / 60.0

        parts: list[str] = [
            f'''// ScholarDeck Companion Presenter Playbook (A4 Editorial Lecture Monograph)
#let sd-bg = rgb("#{tokens.bg}")
#let sd-surface = rgb("#{tokens.surface}")
#let sd-border = rgb("#{tokens.border}")
#let sd-fg = rgb("#{tokens.fg}")
#let sd-muted = rgb("#{tokens.muted}")
#let sd-subtle = rgb("#{tokens.subtle}")
#let sd-primary = rgb("#{tokens.primary}")
#let sd-primary-soft = rgb("#{tokens.primary_soft}")
#let sd-accent = rgb("#{tokens.accent}")
#let sd-accent-soft = rgb("#{tokens.accent_soft}")
#let sd-ok = rgb("#{tokens.ok}")

#let sd-head = {head_fonts}
#let sd-body = {body_fonts}
#let sd-mono = {mono_fonts}

#set page(
  paper: "a4",
  margin: (x: 19mm, top: 20mm, bottom: 20mm),
  fill: sd-bg,
  header: context {{
    if counter(page).get().first() > 1 [
      #set text(size: 8pt, fill: sd-subtle, font: sd-body)
      {_typ_escape(ir.meta.title)} #h(1fr) #text(fill: sd-primary, weight: "bold")[讲演思路与知识细节精讲手册]
      #v(-4pt)
      #line(length: 100%, stroke: 0.45pt + sd-border)
    ]
  }},
  footer: context {{
    set text(size: 8pt, fill: sd-subtle, font: sd-body)
    line(length: 100%, stroke: 0.45pt + sd-border)
    v(3pt)
    [ScholarDeck Presenter Companion · Zero-Prerequisite Guide #h(1fr) #counter(page).display("1 / 1", both: true)]
  }},
)
#set text(font: sd-body, size: 9.8pt, fill: sd-fg, lang: "zh")
#set par(leading: 0.78em, justify: false)

#let sec-heading(num, title) = {{
  v(12pt)
  block(width: 100%, sticky: true, below: 8pt, inset: (bottom: 5pt), stroke: (bottom: 1.2pt + sd-primary))[
    #text(font: sd-mono, size: 9pt, weight: "bold", fill: sd-accent)[PART #num] #h(6pt)
    #text(font: sd-head, size: 14.5pt, weight: "bold", fill: sd-fg)[#title]
  ]
}}

#let sub-label(title, col: sd-primary) = {{
  v(5pt)
  block(width: 100%, sticky: true, below: 3pt)[
    #text(font: sd-body, size: 9pt, weight: "bold", fill: col)[▪ #title]
  ]
}}

// ---- Cover Header Banner (Editorial Monograph Style) ----
#rect(width: 100%, height: 3pt, fill: sd-primary, stroke: none)
#v(-3pt)
#rect(width: 26%, height: 1.5pt, fill: sd-accent, stroke: none)
#v(10pt)
#text(font: sd-mono, size: 8.5pt, weight: "bold", fill: sd-accent, tracking: 0.08em)[PRESENTER COMPANION PLAYBOOK · 零基础汇报思路与知识细节精讲]
#v(6pt)
#text(font: sd-head, size: 20pt, weight: "bold", fill: sd-fg)[{_typ_rich(ir.meta.title)}]
'''
        ]
        if ir.meta.subtitle:
            parts.append(f'#v(4pt)\n#text(font: sd-head, size: 10.5pt, style: "italic", fill: sd-muted)[{_typ_rich(ir.meta.subtitle)}]')

        authors_s = " · ".join(ir.meta.authors)
        venue_s = " | ".join(x for x in (ir.meta.affiliation, ir.meta.venue_or_date) if x)
        meta_line = "   ·   ".join(x for x in (authors_s, venue_s) if x)
        parts.append(f'#v(7pt)\n#text(size: 8.8pt, fill: sd-subtle)[{_typ_escape(meta_line)}]')
        parts.append(
            f'''#v(8pt)
#block(width: 100%, fill: sd-surface, inset: (x: 12pt, y: 9pt), stroke: (left: 2.5pt + sd-primary, top: 0.5pt + sd-border, bottom: 0.5pt + sd-border))[
  #grid(
    columns: (1fr, 1fr, 1fr),
    column-gutter: 12pt,
    [#text(font: sd-mono, size: 7.5pt, fill: sd-subtle)[SLIDES] \\ #text(size: 10pt, weight: "bold", fill: sd-fg)[{len(ir.units)} 页（主 {main_count} + 备 {backup_count}）]],
    [#text(font: sd-mono, size: 7.5pt, fill: sd-subtle)[EST. DURATION] \\ #text(size: 10pt, weight: "bold", fill: sd-fg)[约 {est_min:.1f} 分钟（预算 {ir.meta.duration_minutes:.0f} min）]],
    [#text(font: sd-mono, size: 7.5pt, fill: sd-subtle)[AUDIENCE] \\ #text(size: 10pt, weight: "bold", fill: sd-fg)[{_typ_escape(ir.meta.audience)}]],
  )
]'''
        )

        # ---- Part 1: Macro Storyline & Pacing ----
        parts.append('#sec-heading("01", "核心科学问题、演讲思路与节奏地图")')
        if ir.narrative_arc.central_question:
            parts.append(
                f'''#block(width: 100%, inset: (left: 11pt, y: 5pt), stroke: (left: 2.4pt + sd-accent))[
  #text(size: 9pt, weight: "bold", fill: sd-accent)[核心科学问题（Central RQ）] \\
  #text(size: 10.2pt, weight: "bold", fill: sd-fg)[{_typ_rich(ir.narrative_arc.central_question)}]
]'''
            )
        if ir.narrative_arc.thesis_statement:
            parts.append(f'#v(5pt)\n*一句话总论点*：{_typ_rich(ir.narrative_arc.thesis_statement)}')
        if ir.narrative_arc.storyline_overview:
            parts.append(f'#sub-label("全局起承转合与讲台节奏策略")\n{_typ_paragraphs(ir.narrative_arc.storyline_overview)}')
        if ir.narrative_arc.core_contributions:
            parts.append('#sub-label("听众最应记住的核心贡献")')
            for i, c in enumerate(ir.narrative_arc.core_contributions, start=1):
                parts.append(f'+ {_typ_rich(c)}')
        if ir.narrative_arc.sections:
            parts.append('#sub-label("章节节奏分配表")')
            rows_typ = [
                'table.hline(stroke: 1.2pt + sd-fg),',
                'table.header([*章节*], [*页码*], [*用时*], [*本阶段推进目标*]),',
                'table.hline(stroke: 0.75pt + sd-fg),',
            ]
            for s_i, sec in enumerate(ir.narrative_arc.sections, start=1):
                sec_indices = [
                    idx for idx, u in enumerate(ir.units, start=1) if u.section_id == sec.id and u.role != "backup"
                ]
                if sec_indices:
                    rng_s = f"P{sec_indices[0]:02d}–P{sec_indices[-1]:02d}" if len(sec_indices) > 1 else f"P{sec_indices[0]:02d}"
                    sec_secs = sum(ir.units[idx - 1].estimated_seconds for idx in sec_indices)
                    goal_txt = ir.units[sec_indices[-1] - 1].assertion
                else:
                    rng_s, sec_secs, goal_txt = "—", int(sec.time_budget_min * 60), "—"
                rows_typ.append(
                    f'[*0{s_i}. {_typ_escape(sec.title)}*], [{rng_s}], [{sec_secs/60.0:.1f} min], [{_typ_rich(goal_txt)}],'
                )
            rows_typ.append('table.hline(stroke: 1.2pt + sd-fg),')
            parts.append(
                '#table(columns: (auto, auto, auto, 1fr), inset: (x: 6pt, y: 5pt), stroke: (x: none, y: 0.4pt + sd-border),\n'
                + "\n".join(rows_typ)
                + "\n)"
            )

        # ---- Part 2: Zero-Prerequisite Glossary ----
        if ir.narrative_arc.prerequisite_glossary:
            parts.append('#sec-heading("02", "零基础前置概念与符号速查（上台前 3 分钟必读）")')
            g_rows = [
                'table.hline(stroke: 1.2pt + sd-fg),',
                'table.header([*概念*], [*符号*], [*一句话直觉*], [*严谨含义与本文作用*]),',
                'table.hline(stroke: 0.75pt + sd-fg),',
            ]
            for g in ir.narrative_arc.prerequisite_glossary:
                g_rows.append(
                    f'[*#text(fill: sd-primary)[{_typ_rich(g.term)}]*], [{_typ_rich(g.symbol or "—")}], [{_typ_rich(g.intuition)}], [{_typ_rich(g.formal_def or "—")}],'
                )
            g_rows.append('table.hline(stroke: 1.2pt + sd-fg),')
            parts.append(
                '#table(columns: (auto, auto, 1fr, 1.35fr), inset: (x: 6pt, y: 5.5pt), stroke: (x: none, y: 0.4pt + sd-border),\n'
                + "\n".join(g_rows)
                + "\n)"
            )

        # ---- Part 3: Slide-by-Slide Walkthrough ----
        part_num = "03" if ir.narrative_arc.prerequisite_glossary else "02"
        parts.append(f'#sec-heading("{part_num}", "逐页汇报思路、口语讲稿与知识细节精讲")')

        for idx, u in enumerate(ir.units, start=1):
            role_lbl = "BACKUP Q&A" if u.role == "backup" else ("COVER" if u.role == "cover" else ("SECTION" if u.role == "section_divider" else f"SLIDE {idx:02d}"))
            sec_meta = sec_title_map.get(u.section_id)
            sec_tag = f"  ·  0{sec_meta[0]} {sec_meta[1]}" if sec_meta else ""

            # Slide header block (sticky so title never orphans from content!)
            header_typ = (
                f'#v(10pt)\n'
                f'#block(width: 100%, sticky: true, inset: (top: 6pt, bottom: 4pt), stroke: (top: 1.6pt + sd-primary, bottom: 0.5pt + sd-border))[\n'
                f'  #text(font: sd-mono, size: 8pt, weight: "bold", fill: {"sd-accent" if u.role == "backup" else "sd-primary"})[{role_lbl}{_typ_escape(sec_tag)}] '
                f'#h(1fr) #text(font: sd-mono, size: 8pt, fill: sd-subtle)[预计 {u.estimated_seconds}s · {_typ_escape(u.page_job)}]\n'
                f'  #v(3pt)\n'
                f'  #text(font: sd-head, size: 12.2pt, weight: "bold", fill: sd-fg)[第 {idx:02d} 页｜{_typ_rich(u.assertion)}]\n'
            )
            if u.question_hook:
                header_typ += f'  #v(2pt)\n  #text(size: 8.8pt, fill: sd-accent)[▪ 本页定位：{_typ_rich(u.question_hook)}]\n'
            header_typ += ']'
            parts.append(header_typ)

            # Embedded visual / formula / table quick reference matching the projector screen
            for b in u.blocks:
                if b.type == "formula" and b.latex:
                    t_math = latex_to_typst_math(b.latex)
                    if b.equation_tag:
                        tag_c = f'#text(font: sd-head, size: 8.5pt, style: "italic", fill: sd-subtle)[{_typ_escape(b.equation_tag)}]'
                        eq_inner = f'#grid(columns: (1fr, auto), align: (center + horizon, right + horizon), [$ {t_math} $], [{tag_c}])'
                    else:
                        eq_inner = f'#align(center)[$ {t_math} $]'
                    parts.append(
                        f'#block(width: 100%, breakable: false, inset: (x: 10pt, y: 7pt), fill: sd-surface, stroke: (left: 2.2pt + sd-primary, top: 0.4pt + sd-border, bottom: 0.4pt + sd-border))['
                        f'{eq_inner}]'
                    )
                elif b.type == "theorem":
                    is_sec = b.env_kind in {"Assumption", "Remark"}
                    scol = "sd-accent" if is_sec else "sd-primary"
                    lbl = _typ_rich(b.env_label or b.title or b.env_kind)
                    th_lines = [f'#text(font: sd-head, size: 9.8pt, weight: "bold", fill: {scol})[{lbl}]']
                    if b.body:
                        p_typ = "\n#v(3pt)\n".join(
                            f'#text(size: 9.3pt, fill: sd-fg)[{_typ_rich(ln.strip())}]'
                            for ln in b.body.strip().split("\n")
                            if ln.strip()
                        )
                        th_lines.append(f'#v(3pt)\n{p_typ}')
                    if b.latex:
                        tm = latex_to_typst_math(b.latex)
                        tag_c = f'#text(font: sd-head, size: 8.2pt, style: "italic", fill: sd-subtle)[{_typ_escape(b.equation_tag)}]' if b.equation_tag else ""
                        if b.equation_tag:
                            th_lines.append(f'#v(4pt)\n#grid(columns: (1fr, auto), align: (center + horizon, right + horizon), [$ {tm} $], [{tag_c}])')
                        else:
                            th_lines.append(f'#v(4pt)\n#align(center)[$ {tm} $]')
                    if b.proof_sketch:
                        qed_s = " #h(1fr) $square$" if b.show_qed else ""
                        th_lines.append(f'#v(4pt)\n#line(length: 100%, stroke: 0.4pt + sd-border)\n#v(2pt)\n#text(size: 8.8pt, fill: sd-muted)[{_typ_rich(b.proof_sketch.rstrip(" □"))}{qed_s}]')
                    parts.append(
                        f'#block(width: 100%, breakable: false, inset: (x: 10pt, y: 7pt), fill: sd-surface, stroke: (left: 2.4pt + {scol}, top: 0.4pt + sd-border, bottom: 0.4pt + sd-border))[\n'
                        + "\n".join(th_lines) + "\n]"
                    )
                elif b.type == "algorithm":
                    al_lines = [
                        f'#block(width: 100%, breakable: false, inset: (y: 5pt), stroke: (top: 1.2pt + sd-fg, bottom: 1.2pt + sd-fg))[',
                        f'  #text(font: sd-head, size: 9.5pt, weight: "bold", fill: sd-fg)[{_typ_rich(b.title or "Algorithm 1")}]',
                        '  #v(2pt) #line(length: 100%, stroke: 0.65pt + sd-fg) #v(3pt)',
                    ]
                    if b.algo_inputs:
                        al_lines.append(f'  #text(size: 8.6pt, fill: sd-muted)[*Input:* {_typ_rich(b.algo_inputs)}] #linebreak()')
                    if b.algo_outputs:
                        al_lines.append(f'  #text(size: 8.6pt, fill: sd-muted)[*Output:* {_typ_rich(b.algo_outputs)}] #linebreak()')
                    for s_i, st in enumerate(b.steps[:14], start=1):
                        al_lines.append(f'  #block(below: 2.5pt)[#text(font: sd-mono, size: 8pt, fill: sd-subtle)[{s_i:2d}:] #h(5pt) #text(size: 8.9pt, fill: sd-fg)[{_typ_rich(st)}]]')
                    al_lines.append(']')
                    parts.append("\n".join(al_lines))
                elif b.type in {"visual_ref", "chart_spec", "diagram_spec"}:
                    p = self._resolve_asset(b, tokens, assets_dir)
                    if p and p.is_file():
                        rel = self._copy_asset(p, out_dir)
                        cap_typ = f'\n#align(center)[#text(size: 8pt, fill: sd-subtle)[{_typ_rich(b.caption)}]]' if b.caption else ""
                        parts.append(
                            f'#block(width: 100%, inset: (y: 4pt))[#align(center)[#image("{_typ_str(rel)}", width: 88%)]{cap_typ}]'
                        )
                elif b.type == "code" and b.code:
                    ref_s = _typ_str(b.source_ref or b.language)
                    code_s = _typ_str("\n".join(b.code.splitlines()[:18]))
                    parts.append(
                        f'#block(width: 100%, fill: sd-surface, inset: 8pt, stroke: (top: 1pt + sd-primary, bottom: 0.5pt + sd-border))['
                        f'#text(font: sd-mono, size: 7.8pt, weight: "bold", fill: sd-primary)["{ref_s}"] #v(3pt) '
                        f'#text(font: sd-mono, size: 7.8pt, fill: sd-fg)[#raw("{code_s}", lang: "{_typ_str(b.language or "python")}", block: true)]]'
                    )

            # Spoken Script (Verbatim delivery block — keep compact scripts unbroken so header never orphans!)
            script = (u.presentation_script or u.speaker_notes).strip()
            if script:
                breakable_flag = "false" if len(script) <= 520 else "true"
                parts.append(
                    f'#block(width: 100%, breakable: {breakable_flag}, fill: sd-surface, inset: (x: 10pt, y: 7pt), stroke: (left: 2.2pt + sd-accent))[\n'
                    f'  #block(sticky: true, below: 3pt)[#text(size: 8.6pt, weight: "bold", fill: sd-accent)[上台口语参考稿（可直接照讲 / 微调）]]\n'
                    f'  #text(size: 9.5pt, fill: sd-fg)[{_typ_paragraphs(script)}]\n'
                    f']'
                )

            # Knowledge Deep Dive
            deep = u.knowledge_deep_dive.strip() or _auto_knowledge_notes(u)
            if deep:
                parts.append(f'#sub-label("背后知识细节与原理精讲", col: sd-primary)\n{_typ_paragraphs(deep)}')

            # Delivery Tips & Transition Cue
            cue_bits: list[str] = []
            if u.delivery_tips:
                cue_bits.append(f'*控场提示*：{_typ_rich(u.delivery_tips)}')
            if u.transition_cue:
                cue_bits.append(f'*衔接下页*：{_typ_rich(u.transition_cue)}')
            if u.footnote_citations:
                cue_bits.append(f'*参考文献*：{_typ_escape(" · ".join(u.footnote_citations))}')
            if cue_bits:
                parts.append(
                    f'#block(width: 100%, inset: (top: 4pt, bottom: 2pt), stroke: (top: 0.4pt + sd-border))[\n'
                    f'  #text(size: 8.6pt, fill: sd-muted)[{"  |  ".join(cue_bits)}]\n'
                    f']'
                )

        # ---- Part 4: Drop List ----
        next_num = int(part_num) + 1
        if ir.narrative_arc.drop_list:
            parts.append(f'#sec-heading("0{next_num}", "刻意舍弃与备选策略（避免上台跑偏）")')
            d_rows = [
                'table.hline(stroke: 1.2pt + sd-fg),',
                'table.header([*精简/后置内容*], [*处理策略*], [*取舍理由*]),',
                'table.hline(stroke: 0.75pt + sd-fg),',
            ]
            for d in ir.narrative_arc.drop_list:
                d_rows.append(f'[* {_typ_rich(d.item)} *], [`{_typ_str(d.action)}`], [{_typ_rich(d.reason)}],')
            d_rows.append('table.hline(stroke: 1.2pt + sd-fg),')
            parts.append(
                '#table(columns: (1fr, auto, 1.5fr), inset: (x: 6pt, y: 5pt), stroke: (x: none, y: 0.4pt + sd-border),\n'
                + "\n".join(d_rows)
                + "\n)"
            )
            next_num += 1

        # ---- Part 5: Anticipated Q&A Playbook ----
        if ir.narrative_arc.anticipated_qa:
            parts.append(f'#sec-heading("0{next_num}", "高频尖锐 Q&A 应对预案")')
            for i, qa in enumerate(ir.narrative_arc.anticipated_qa, start=1):
                ref_s = f' #h(1fr) #text(font: sd-mono, size: 7.8pt, fill: sd-subtle)[Ref: {_typ_escape(qa.reference_slide)}]' if qa.reference_slide else ""
                deep_s = f'\n#v(3pt)\n*深层展开*：{_typ_paragraphs(qa.deep_explanation)}' if qa.deep_explanation else ""
                parts.append(
                    f'#block(width: 100%, breakable: false, below: 8pt, inset: (x: 10pt, y: 7pt), fill: sd-surface, stroke: (left: 2.2pt + sd-ok, top: 0.4pt + sd-border, bottom: 0.4pt + sd-border))[\n'
                    f'  #text(font: sd-head, size: 10.2pt, weight: "bold", fill: sd-fg)[Q{i}. {_typ_rich(qa.question)}]{ref_s}\n'
                    f'  #v(4pt)\n'
                    f'  *10 秒核心答复*：{_typ_rich(qa.short_answer)}{deep_s}\n'
                    f']'
                )

        return "\n\n".join(parts) + "\n"

    def compile(self, ir: PresentationIR, theme: ThemePack, assets_dir: Path, out_dir: Path) -> BuildArtifact:
        out_dir.mkdir(parents=True, exist_ok=True)
        tokens = theme.tokens
        warnings: list[str] = []

        # 1. Write complete Markdown companion guide (<deck_id>_guide.md)
        md_content = self._build_markdown(ir, tokens, assets_dir, out_dir)
        md_path = out_dir / f"{ir.deck_id}_guide.md"
        md_path.write_text(md_content, encoding="utf-8")

        # 2. Compile editorial A4 Typst PDF companion guide (<deck_id>_guide.pdf)
        typ_src = self._build_typst_source(ir, tokens, assets_dir, out_dir)
        typ_path = out_dir / f"{ir.deck_id}_guide.typ"
        pdf_path = out_dir / f"{ir.deck_id}_guide.pdf"
        typ_path.write_text(typ_src, encoding="utf-8")

        if not typst_available():
            warnings.append(
                "Typst compiler unavailable on this architecture; delivered Markdown Presenter's Guide (.md) only."
            )
            return BuildArtifact(
                target="guide",
                output_path=str(md_path),
                source_path=str(md_path),
                slide_count=len(ir.units),
                warnings=warnings,
                metadata={
                    "markdown_path": str(md_path),
                    "pdf_path": None,
                    "typst_source_path": str(typ_path),
                    "unit_count": len(ir.units),
                    "glossary_terms": len(ir.narrative_arc.prerequisite_glossary),
                    "qa_count": len(ir.narrative_arc.anticipated_qa),
                },
            )

        try:
            pdf_bytes = compile_typst_file(typ_path, root=out_dir)
        except Exception as exc:
            warnings.append(f"Initial guide Typst compile failed ({exc}); retried with code-formatted math fallback.")
            safe_src = re.sub(r"\$([^$\n]+)\$", lambda m: f"`{m.group(1).strip()}`", typ_src)
            typ_path.write_text(safe_src, encoding="utf-8")
            pdf_bytes = compile_typst_file(typ_path, root=out_dir)

        try:
            pdf_path.write_bytes(pdf_bytes)
        except PermissionError:
            for ver in range(2, 100):
                cand = out_dir / f"{ir.deck_id}_guide_v{ver}.pdf"
                try:
                    cand.write_bytes(pdf_bytes)
                    warnings.append(f"'{pdf_path.name}' is locked by a PDF viewer; saved to '{cand.name}'.")
                    pdf_path = cand
                    break
                except PermissionError:
                    continue
            else:
                raise

        page_count = 1
        try:
            doc = fitz.open(str(pdf_path))
            page_count = len(doc)
            doc.close()
        except Exception:
            pass

        return BuildArtifact(
            target="guide",
            output_path=str(pdf_path),
            source_path=str(md_path),
            slide_count=page_count,
            warnings=warnings,
            metadata={
                "markdown_path": str(md_path),
                "typst_source_path": str(typ_path),
                "page_count": page_count,
                "glossary_terms": len(ir.narrative_arc.prerequisite_glossary),
                "qa_count": len(ir.narrative_arc.anticipated_qa),
            },
        )
