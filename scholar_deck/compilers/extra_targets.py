"""Multi-format 'Beyond PPT' target compilers sharing the exact same PresentationIR: A0 Poster, 1-Page Brief / Q&A Handout, and Slidev Web Deck."""
from __future__ import annotations

from pathlib import Path

from .typst_runtime import compile_typst_file, typst_available

from ..models import BuildArtifact, ContentBlock, PresentationIR, ThemePack, ThemeTokens
from ..visuals import MatplotlibChartGenerator, VectorDiagramGenerator
from .typst_touying import _typ_escape, _typ_rich, _typ_str, latex_to_typst_math


class AcademicPosterCompiler:
    """Port 3 implementation: Compiles PresentationIR -> A0 Landscape 3-Column Editorial Academic Poster PDF via Typst."""

    target_id = "poster"
    ir_min_version = "1.0"

    def __init__(self) -> None:
        self._chart_gen = MatplotlibChartGenerator()
        self._diagram_gen = VectorDiagramGenerator()

    def _copy_asset(self, img_path: Path, out_dir: Path) -> str:
        sub = out_dir / "_poster_assets"
        sub.mkdir(parents=True, exist_ok=True)
        dest = sub / img_path.name
        if img_path.resolve() != dest.resolve():
            dest.write_bytes(img_path.read_bytes())
        return f"_poster_assets/{img_path.name}"

    def _render_block(self, blk: ContentBlock, tokens: ThemeTokens, assets_dir: Path, out_dir: Path) -> str:
        if blk.type == "key_points":
            lines = []
            for it in blk.items[:5]:
                if isinstance(it, dict):
                    lead = _typ_rich(str(it.get("claim") or it.get("title") or ""))
                    detail = _typ_rich(str(it.get("detail") or it.get("text") or ""))
                    lines.append(f"- *{lead}*：{detail}" if lead else f"- {detail}")
                else:
                    lines.append(f"- {_typ_rich(str(it))}")
            return "\n".join(lines)
        if blk.type == "metric_callouts":
            items = [it for it in blk.items if isinstance(it, dict)][:3]
            if not items:
                return ""
            cols = ", ".join(["1fr"] * len(items))
            cells = [
                f'box(width: 100%, inset: (top: 10pt, bottom: 6pt, x: 4pt), stroke: (top: 2.5pt + rgb("#{tokens.accent if it.get("highlight") else tokens.primary}")))[#text(size: 30pt, weight: "bold", fill: rgb("#{tokens.accent if it.get("highlight") else tokens.primary}"))[{_typ_rich(str(it.get("value", "")))}] \\ #text(size: 16pt, weight: "bold")[{_typ_rich(str(it.get("label", "")))}]]'
                for it in items
            ]
            return f"#grid(columns: ({cols}), gutter: 18pt, " + ", ".join(cells) + ")"
        if blk.type == "theorem":
            lbl = _typ_rich(blk.env_label or blk.title or blk.env_kind)
            inner = [f'#text(size: 17pt, weight: "bold", fill: rgb("#{tokens.primary}"))[{lbl}]']
            if blk.body:
                inner.append(f'#v(6pt)\n#text(size: 16pt)[{_typ_rich(blk.body)}]')
            if blk.latex:
                inner.append(f'#v(8pt)\n#align(center)[$ {latex_to_typst_math(blk.latex)} $]')
            if blk.proof_sketch:
                inner.append(f'#v(6pt)\n#text(size: 14pt, fill: rgb("#{tokens.muted}"))[{_typ_rich(blk.proof_sketch)}]')
            return f'#box(width: 100%, inset: (left: 16pt, y: 10pt, right: 10pt), fill: rgb("#{tokens.surface}"), stroke: (left: 3.5pt + rgb("#{tokens.primary}")))[' + "\n".join(inner) + "]"
        if blk.type == "algorithm":
            rows = [f'*{_typ_rich(blk.title or "Algorithm 1")}* \\ #line(length: 100%, stroke: 1pt + rgb("#{tokens.fg}"))']
            for idx, st in enumerate(blk.steps[:10], start=1):
                rows.append(f'#text(size: 14.5pt)[{idx}. {_typ_rich(st)}] \\ ')
            return f'#box(width: 100%, inset: (y: 10pt, x: 6pt), stroke: (top: 2pt + rgb("#{tokens.fg}"), bottom: 2pt + rgb("#{tokens.fg}")))[' + "\n".join(rows) + "]"
        if blk.type == "formula":
            tag_part = f' #h(1fr) #text(size: 15pt, fill: rgb("#{tokens.subtle}"))[{_typ_escape(blk.equation_tag)}]' if blk.equation_tag else ""
            return f'#box(width: 100%, inset: (y: 16pt, x: 10pt), stroke: (top: 1pt + rgb("#{tokens.border}"), bottom: 1pt + rgb("#{tokens.border}")))[#align(center)[$ {latex_to_typst_math(blk.latex)} ${tag_part}]]'
        if blk.type in {"visual_ref", "chart_spec", "diagram_spec"}:
            p: Path | None = None
            if blk.type == "visual_ref" and blk.asset_path:
                cand = Path(blk.asset_path)
                if not cand.is_absolute():
                    cand = assets_dir / blk.asset_path
                if cand.is_file():
                    p = cand
            elif blk.type == "chart_spec":
                p = Path(self._chart_gen.render(blk.spec, tokens, assets_dir / "generated").png_path)
            elif blk.type == "diagram_spec":
                p = Path(self._diagram_gen.render(blk.spec, tokens, assets_dir / "generated").png_path)
            if p and p.is_file():
                rel = self._copy_asset(p, out_dir)
                cap = f'\n#align(center)[#text(size: 14pt, fill: rgb("#{tokens.subtle}"))[{_typ_rich(blk.caption)}]]' if blk.caption else ""
                return f'#align(center)[#image("{_typ_str(rel)}", width: 96%)]{cap}'
        if blk.type == "table" and (blk.headers or blk.rows):
            n_cols = len(blk.headers) if blk.headers else len(blk.rows[0])
            cols = ", ".join(["1fr"] * n_cols)
            rows_typ = []
            if blk.headers:
                rows_typ.append(", ".join(f'table.cell(fill: rgb("#{tokens.surface}"))[*#text(size: 15pt)[{_typ_rich(h)}]*]' for h in blk.headers))
            for r in blk.rows[:6]:
                rows_typ.append(", ".join(f'table.cell[#text(size: 14pt)[{_typ_rich(str(r[i]) if i < len(r) else "")}]]' for i in range(n_cols)))
            return f'#table(columns: ({cols}), inset: 10pt, stroke: (x: none, y: 1pt + rgb("#{tokens.border}")), ' + ", ".join(rows_typ) + ")"
        if blk.type in {"callout", "quote"}:
            return f'#box(width: 100%, inset: (left: 16pt, y: 8pt, right: 6pt), stroke: (left: 3.5pt + rgb("#{tokens.primary}")))[#text(size: 17pt)[{_typ_rich(blk.body)}]]'
        return ""

    def compile(self, ir: PresentationIR, theme: ThemePack, assets_dir: Path, out_dir: Path) -> BuildArtifact:
        out_dir.mkdir(parents=True, exist_ok=True)
        tokens = theme.tokens
        main_units = [u for u in ir.units if u.role == "main" and u.include_in_poster]
        main_units.sort(key=lambda u: u.poster_priority)
        selected = main_units[:9]
        head_fonts = f'("{tokens.latin_heading_font}", "{tokens.heading_font}", "Noto Serif SC", "Source Han Serif SC", "Georgia")'
        body_fonts = f'("{tokens.latin_body_font}", "{tokens.body_font}", "Noto Sans SC", "Source Han Sans CN", "Segoe UI", "DejaVu Sans")'
        cols: list[list[str]] = [[], [], []]
        for idx, u in enumerate(selected):
            body_parts = [self._render_block(b, tokens, assets_dir, out_dir) for b in u.blocks[:2]]
            body_str = "\n#v(14pt)\n".join(p for p in body_parts if p)
            hook = f'  #text(size: 14pt, style: "italic", fill: rgb("#{tokens.muted}"))[{_typ_rich(u.question_hook)}]\n  #v(8pt)\n' if u.question_hook else ""
            card = (
                f'#box(width: 100%, inset: (top: 14pt, bottom: 18pt, x: 6pt), stroke: (top: 2.5pt + rgb("#{tokens.primary}")))[\n'
                f'  #text(font: {head_fonts}, size: 22pt, weight: "bold", fill: rgb("#{tokens.fg}"))[{_typ_rich(u.assertion)}]\n'
                f'  #v(6pt)\n'
                f'{hook}'
                f'  {body_str}\n'
                f']\n#v(16pt)'
            )
            cols[idx % 3].append(card)

        authors_line = " · ".join(ir.meta.authors) + (f"  |  {ir.meta.affiliation}" if ir.meta.affiliation else "")
        lead_line = ir.narrative_arc.central_question or ir.narrative_arc.thesis_statement
        typ_src = f'''// ScholarDeck v0.2 A0 Landscape Editorial Academic Poster compiled from PresentationIR
#set page(width: 1189mm, height: 841mm, margin: 24mm, fill: rgb("#{tokens.bg}"))
#set text(font: {body_fonts}, size: 17pt, fill: rgb("#{tokens.fg}"), lang: "zh")

#box(width: 100%, inset: (top: 18pt, bottom: 22pt), stroke: (top: 6pt + rgb("#{tokens.primary}"), bottom: 1.5pt + rgb("#{tokens.border}")))[
  #text(font: {head_fonts}, size: 46pt, weight: "bold", fill: rgb("#{tokens.fg}"))[{_typ_rich(ir.meta.title)}]
  #v(10pt)
  #text(size: 21pt, fill: rgb("#{tokens.muted}"))[{_typ_escape(authors_line or ir.meta.venue_or_date)}]
  #if "{_typ_str(lead_line)}" != "" [
    #v(12pt)
    #box(inset: (left: 14pt, y: 4pt), stroke: (left: 4pt + rgb("#{tokens.accent}")))[
      #text(size: 20pt, fill: rgb("#{tokens.primary}"))[{_typ_rich(lead_line)}]
    ]
  ]
]
#v(24pt)
#grid(
  columns: (1fr, 1fr, 1fr),
  gutter: 28pt,
  [{"".join(cols[0])}],
  [{"".join(cols[1])}],
  [{"".join(cols[2])}],
)
'''
        typ_path = out_dir / f"{ir.deck_id}_poster.typ"
        pdf_path = out_dir / f"{ir.deck_id}_poster.pdf"
        typ_path.write_text(typ_src, encoding="utf-8")
        try:
            pdf_path.write_bytes(compile_typst_file(typ_path, root=out_dir))
        except Exception:
            import re as _re

            safe_src = _re.sub(r"\$\s*([^$]+)\s*\$", lambda m: f"`{m.group(1).strip()}`", typ_src)
            typ_path.write_text(safe_src, encoding="utf-8")
            pdf_path.write_bytes(compile_typst_file(typ_path, root=out_dir))
        return BuildArtifact(
            target="poster",
            output_path=str(pdf_path),
            source_path=str(typ_path),
            slide_count=1,
            metadata={"format": "A0-landscape", "cards": len(selected)},
        )


class BriefHandoutCompiler:
    """Port 3 implementation: Compiles PresentationIR -> 1-Page Executive Brief + Defense Q&A Handout (MD + PDF)."""

    target_id = "brief"
    ir_min_version = "1.0"

    def compile(self, ir: PresentationIR, theme: ThemePack, assets_dir: Path, out_dir: Path) -> BuildArtifact:
        out_dir.mkdir(parents=True, exist_ok=True)
        tokens = theme.tokens
        md_lines = [
            f"# {ir.meta.title}",
            "",
            f"- **Genre**: `{ir.meta.genre}` | **Audience**: {ir.meta.audience} | **Target Duration**: {ir.meta.duration_minutes:.0f} min",
            f"- **Authors**: {', '.join(ir.meta.authors) or '—'} | **Affiliation**: {ir.meta.affiliation or '—'}",
            "",
        ]
        if ir.narrative_arc.central_question:
            md_lines += ["## Central Research Question", "", f"> {ir.narrative_arc.central_question}", ""]
        if ir.narrative_arc.thesis_statement:
            md_lines += ["## Core Thesis Statement", "", f"> {ir.narrative_arc.thesis_statement}", ""]
        if ir.narrative_arc.core_contributions:
            md_lines += ["## Key Contributions", ""] + [f"- {c}" for c in ir.narrative_arc.core_contributions] + [""]

        md_lines += ["## Slide-by-Slide Assertion & Speaker Script", ""]
        for idx, u in enumerate(ir.units, start=1):
            badge = "[BACKUP] " if u.role == "backup" else ""
            md_lines.append(f"### {idx:02d}. {badge}{u.assertion}")
            if u.question_hook:
                md_lines.append(f"- **Guiding Question**: {u.question_hook}")
            md_lines.append(f"- Role: `{u.role}` | Job: `{u.page_job}` | Est: `{u.estimated_seconds}s` | Evidence: `{', '.join(u.evidence_refs) or 'none'}`")
            if u.speaker_notes:
                md_lines.append(f"- **Speaking Notes**: {u.speaker_notes}")
            if u.transition_cue:
                md_lines.append(f"- **Next Transition**: {u.transition_cue}")
            md_lines.append("")

        if ir.narrative_arc.drop_list:
            md_lines += ["## Deliberate Omissions & Backup Strategy (Drop List)", ""]
            for d in ir.narrative_arc.drop_list:
                md_lines.append(f"- **{d.item}** → `{d.action}`: {d.reason}")
            md_lines.append("")

        md_path = out_dir / f"{ir.deck_id}_brief.md"
        md_path.write_text("\n".join(md_lines), encoding="utf-8")

        # Also compile a clean A4 Typst PDF handout for committee members
        head_fonts = f'("{tokens.latin_heading_font}", "{tokens.heading_font}", "Noto Serif SC", "Source Han Serif SC", "Georgia")'
        body_fonts = f'("{tokens.latin_body_font}", "{tokens.body_font}", "Noto Sans SC", "Source Han Sans CN", "Segoe UI", "DejaVu Sans")'
        items_typ = []
        for idx, u in enumerate(ir.units, start=1):
            tag = "[BACKUP] " if u.role == "backup" else ""
            hook = f'\n#text(size: 8.8pt, style: "italic", fill: rgb("#{tokens.primary}"))[{_typ_rich(u.question_hook)}]' if u.question_hook else ""
            note = f'\n#text(size: 9.2pt, fill: rgb("#{tokens.muted}"))[{_typ_rich(u.speaker_notes[:260])}]' if u.speaker_notes else ""
            items_typ.append(
                f'#box(width: 100%, inset: (y: 8pt, x: 2pt), stroke: (bottom: 0.5pt + rgb("#{tokens.border}")))[*#{idx:02d}. {_typ_rich(tag + u.assertion)}* #h(1fr) #text(size: 8.5pt, fill: rgb("#{tokens.subtle}"))[{u.estimated_seconds}s]{hook}{note}]'
            )
        rq_block = (
            f'#box(width: 100%, inset: (left: 10pt, y: 4pt), stroke: (left: 2.5pt + rgb("#{tokens.accent}")))[#text(size: 10pt, fill: rgb("#{tokens.fg}"))[*核心问题：* {_typ_rich(ir.narrative_arc.central_question)}]]\n#v(8pt)\n'
            if ir.narrative_arc.central_question
            else ""
        )
        typ_src = f'''#set page(paper: "a4", margin: 18mm, fill: rgb("#{tokens.bg}"))
#set text(font: {body_fonts}, size: 10.2pt, fill: rgb("#{tokens.fg}"), lang: "zh")
#text(font: {head_fonts}, size: 18pt, weight: "bold", fill: rgb("#{tokens.primary}"))[{_typ_rich(ir.meta.title)}]
#v(4pt)
#text(size: 9.5pt, fill: rgb("#{tokens.muted}"))[Academic Briefing & Speaker Handout · {_typ_escape(ir.meta.genre)} · {int(round(ir.meta.duration_minutes))} min]
#v(6pt)
#line(length: 100%, stroke: 1.2pt + rgb("#{tokens.primary}"))
#v(8pt)
{rq_block}{"".join(items_typ)}
'''
        typ_path = out_dir / f"{ir.deck_id}_brief.typ"
        pdf_path = out_dir / f"{ir.deck_id}_brief.pdf"
        typ_path.write_text(typ_src, encoding="utf-8")
        if not typst_available():
            return BuildArtifact(
                target="brief",
                output_path=str(md_path),
                source_path=str(md_path),
                slide_count=1,
                warnings=["Typst compiler unavailable on this architecture; delivered Markdown brief (.md) only."],
                metadata={"markdown_path": str(md_path)},
            )
        try:
            pdf_path.write_bytes(compile_typst_file(typ_path, root=out_dir))
        except Exception:
            import re as _re

            safe_src = _re.sub(r"\$([^$]+)\$", lambda m: f"`{m.group(1).strip()}`", typ_src)
            typ_path.write_text(safe_src, encoding="utf-8")
            pdf_path.write_bytes(compile_typst_file(typ_path, root=out_dir))

        return BuildArtifact(
            target="brief",
            output_path=str(pdf_path),
            source_path=str(md_path),
            slide_count=1,
            metadata={"markdown_path": str(md_path)},
        )


class SlidevCompiler:
    """Port 3 implementation: Compiles PresentationIR -> Interactive Slidev slides.md."""

    target_id = "slidev"
    ir_min_version = "1.0"

    def compile(self, ir: PresentationIR, theme: ThemePack, assets_dir: Path, out_dir: Path) -> BuildArtifact:
        out_dir.mkdir(parents=True, exist_ok=True)
        slides: list[str] = [
            "---",
            "theme: default",
            f'title: "{ir.meta.title.replace(chr(34), "")}"',
            "mdc: true",
            "---",
            "",
            f"# {ir.meta.title}",
            "",
            ir.meta.subtitle or ir.narrative_arc.thesis_statement,
            "",
            f"{' · '.join(ir.meta.authors)}  {ir.meta.affiliation}".strip(),
        ]
        for u in ir.units:
            if u.role == "cover":
                continue
            slides.append("\n---\n")
            if u.role == "section_divider":
                slides.append(f"# {u.assertion}\n")
                if u.subtitle:
                    slides.append(f"{u.subtitle}\n")
            else:
                slides.append(f"## {u.assertion}\n")
                for b in u.blocks:
                    if b.type == "key_points":
                        for it in b.items:
                            if isinstance(it, dict):
                                slides.append(f"- **{it.get('claim', '')}**: {it.get('detail', '')}")
                            else:
                                slides.append(f"- {it}")
                        slides.append("")
                    elif b.type == "formula":
                        slides.append(f"$$\n{b.latex}\n$$\n")
                    elif b.type == "code":
                        slides.append(f"```{b.language}\n{b.code}\n```\n")
                    elif b.type == "table" and b.headers:
                        slides.append("| " + " | ".join(b.headers) + " |")
                        slides.append("| " + " | ".join(["---"] * len(b.headers)) + " |")
                        for r in b.rows[:8]:
                            slides.append("| " + " | ".join(r) + " |")
                        slides.append("")
            if u.speaker_notes:
                slides.append(f"<!--\n{u.speaker_notes}\n-->")

        out_md = out_dir / f"{ir.deck_id}_slidev.md"
        out_md.write_text("\n".join(slides), encoding="utf-8")
        return BuildArtifact(
            target="slidev",
            output_path=str(out_md),
            source_path=str(out_md),
            slide_count=len(ir.units),
        )
