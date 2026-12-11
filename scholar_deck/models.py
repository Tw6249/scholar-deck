"""Versioned domain contracts for ScholarDeck (EvidenceGraph, PresentationIR, ThemePack, AuditReport)."""
from __future__ import annotations

from typing import Any, Literal
from pydantic import BaseModel, Field

IR_SCHEMA_VERSION = "1.0"
EVIDENCE_SCHEMA_VERSION = "1.0"

GenreId = Literal["phd-defense", "lab-meeting", "conference-oral", "paper-reading", "tech-rfc"]
TargetFormat = Literal["pptx", "typst", "guide", "poster", "brief", "slidev"]
UnitRole = Literal["cover", "agenda", "section_divider", "main", "backup", "references", "closing"]
LayoutIntent = Literal[
    "cover_hero",
    "section_anchor",
    "visual_dominant_split",
    "visual_top_columns_bottom",
    "two_column_compare",
    "full_visual_evidence",
    "formula_plus_intuition",
    "code_plus_architecture",
    "table_plus_takeaways",
    "metrics_grid",
    "agenda_roadmap",
    "closing_summary",
    "figure_left_bullets_right",
    "top_banner_split",
    "theorem_left_visual_right",
    "dual_visuals_plus_note",
    "grid_2x2",
    "table_top_summary_bottom",
    "timeline_plus_5grid",
    "table_plus_2x2",
]
BlockType = Literal[
    "visual_ref",
    "chart_spec",
    "diagram_spec",
    "formula",
    "theorem",
    "algorithm",
    "code",
    "table",
    "key_points",
    "metric_callouts",
    "callout",
    "quote",
    "references",
]


# ==================== Evidence Graph (Input Truth Layer) ====================


class EvidenceItem(BaseModel):
    evidence_id: str
    kind: Literal["section", "claim", "metric", "table", "figure", "formula", "code", "citation", "git_change"]
    title: str = ""
    summary: str = ""
    raw_text: str = ""
    source_path: str = ""
    source_locator: str = ""  # e.g. "page 4", "L42-L88", "Table 2"
    numbers: list[str] = Field(default_factory=list)
    metadata: dict[str, Any] = Field(default_factory=dict)


class FigureAsset(BaseModel):
    evidence_id: str
    label: str = ""
    caption: str = ""
    path: str
    source_path: str = ""
    page_number: int | None = None
    width_px: int = 0
    height_px: int = 0
    aspect_ratio: float = 1.5
    kind: Literal["source_vector", "source_bitmap", "pdf_crop", "generated_chart", "generated_diagram", "annotated"] = "pdf_crop"


class TableAsset(BaseModel):
    evidence_id: str
    label: str = ""
    caption: str = ""
    headers: list[str] = Field(default_factory=list)
    rows: list[list[str]] = Field(default_factory=list)
    highlight_rows: list[int] = Field(default_factory=list)
    source_path: str = ""
    source_locator: str = ""


class FormulaAsset(BaseModel):
    evidence_id: str
    label: str = ""
    latex: str
    context: str = ""
    source_path: str = ""
    source_locator: str = ""


class CodeAnchor(BaseModel):
    evidence_id: str
    file_path: str
    symbol: str = ""
    start_line: int = 1
    end_line: int = 1
    language: str = "python"
    snippet: str = ""
    imports: list[str] = Field(default_factory=list)


class EvidenceGraph(BaseModel):
    schema_version: str = EVIDENCE_SCHEMA_VERSION
    deck_id: str
    title: str = ""
    authors: list[str] = Field(default_factory=list)
    abstract: str = ""
    sources: list[str] = Field(default_factory=list)
    items: list[EvidenceItem] = Field(default_factory=list)
    figures: list[FigureAsset] = Field(default_factory=list)
    tables: list[TableAsset] = Field(default_factory=list)
    formulas: list[FormulaAsset] = Field(default_factory=list)
    code_anchors: list[CodeAnchor] = Field(default_factory=list)
    module_edges: list[tuple[str, str]] = Field(default_factory=list)
    citations: dict[str, str] = Field(default_factory=dict)
    ref_catalog: dict[str, dict[str, str]] = Field(default_factory=dict)

    def all_evidence_ids(self) -> set[str]:
        ids = {i.evidence_id for i in self.items}
        ids.update(f.evidence_id for f in self.figures)
        ids.update(t.evidence_id for t in self.tables)
        ids.update(e.evidence_id for e in self.formulas)
        ids.update(c.evidence_id for c in self.code_anchors)
        return ids

    def all_known_numbers(self) -> set[str]:
        nums: set[str] = set()
        for it in self.items:
            nums.update(it.numbers)
        for tbl in self.tables:
            for row in tbl.rows:
                for cell in row:
                    cleaned = cell.strip().replace("%", "").replace(",", "")
                    if cleaned:
                        nums.add(cleaned)
        return nums


# ==================== Theme & Template Schema ====================


class ThemeTokens(BaseModel):
    bg: str = "FFFFFF"
    surface: str = "F4F6FB"
    border: str = "CBD5E1"
    fg: str = "0F172A"
    muted: str = "475569"
    subtle: str = "64748B"
    primary: str = "1020B8"
    primary_soft: str = "E8ECFA"
    accent: str = "C2410C"
    accent_soft: str = "FFEDD5"
    ok: str = "047857"
    warn: str = "B45309"
    danger: str = "B91C1C"
    chart_palette: list[str] = Field(
        default_factory=lambda: ["1020B8", "C2410C", "047857", "6D28D9", "0E7490", "64748B"]
    )
    heading_font: str = "Microsoft YaHei"
    body_font: str = "Microsoft YaHei"
    latin_heading_font: str = "Calibri"
    latin_body_font: str = "Calibri"
    mono_font: str = "Consolas"
    dark_mode: bool = False


class ThemePack(BaseModel):
    id: str
    name: str
    description: str = ""
    tokens: ThemeTokens = Field(default_factory=ThemeTokens)
    template_pptx: str | None = None
    recommended_genres: list[GenreId] = Field(default_factory=list)


class TemplateLayoutSlot(BaseModel):
    idx: int
    name: str
    ph_type: str
    left_in: float
    top_in: float
    width_in: float
    height_in: float


class TemplateLayoutInfo(BaseModel):
    index: int
    name: str
    role_guess: str
    placeholders: list[TemplateLayoutSlot] = Field(default_factory=list)


class TemplateSchema(BaseModel):
    source_path: str
    slide_width_in: float
    slide_height_in: float
    extracted_tokens: ThemeTokens
    layouts: list[TemplateLayoutInfo] = Field(default_factory=list)
    existing_slide_count: int = 0


# ==================== Presentation IR (Medium-Agnostic Semantic Core) ====================


class DropDecision(BaseModel):
    item: str
    action: Literal["move_to_backup", "summarize_in_notes", "omit"] = "move_to_backup"
    reason: str


class GlossaryTerm(BaseModel):
    term: str
    symbol: str = ""
    intuition: str
    formal_def: str = ""


class QaEntry(BaseModel):
    question: str
    short_answer: str
    deep_explanation: str = ""
    reference_slide: str = ""


class SectionSpec(BaseModel):
    id: str
    title: str
    time_budget_min: float = 4.0


class ContentBlock(BaseModel):
    type: BlockType
    title: str = ""
    evidence_ids: list[str] = Field(default_factory=list)
    # key_points / references
    items: list[dict[str, Any] | str] = Field(default_factory=list)
    # visual_ref (static image, animated GIF, or embedded MP4/MOV video)
    asset_path: str = ""
    caption: str = ""
    # Caption shown on the slides themselves. None: same as caption. "": no caption on the slide.
    # The presenter guide always prints the full caption.
    slide_caption: str | None = None
    media_type: Literal["auto", "image", "gif", "video"] = "auto"
    poster_frame_path: str = ""
    autoplay: bool = True
    loop: bool = True
    # chart_spec / diagram_spec
    spec: dict[str, Any] = Field(default_factory=dict)
    # formula
    latex: str = ""
    equation_tag: str = ""
    highlight_terms: dict[str, str] = Field(default_factory=dict)
    # theorem / lemma / proposition / definition / assumption / remark
    env_kind: Literal["Theorem", "Lemma", "Proposition", "Definition", "Assumption", "Corollary", "Remark"] = "Theorem"
    env_label: str = ""  # e.g. "Theorem 1 (Convergence Condition)"
    proof_sketch: str = ""  # concise proof intuition or remark
    show_qed: bool = False  # Only render Q.E.D. □ when explicitly requested (e.g. actual proof)
    # algorithm (LaTeX algorithm2e pseudocode with native inline math)
    algo_inputs: str = ""
    algo_outputs: str = ""
    steps: list[str] = Field(default_factory=list)
    # code
    code: str = ""
    language: str = "python"
    highlight_lines: list[int] = Field(default_factory=list)
    source_ref: str = ""
    # table
    headers: list[str] = Field(default_factory=list)
    rows: list[list[str]] = Field(default_factory=list)
    highlight_rows: list[int] = Field(default_factory=list)
    # callout / quote
    body: str = ""
    tone: Literal["info", "accent", "ok", "warn"] = "info"


class PresentationUnit(BaseModel):
    id: str
    section_id: str = ""
    role: UnitRole = "main"
    page_job: str = "evidence_claim"
    question_hook: str = ""  # Guiding question answered by this slide for audience pacing
    assertion: str
    subtitle: str = ""
    transition_cue: str = ""  # Subtle forward bridge to the next logical step
    layout_intent: LayoutIntent = "visual_dominant_split"
    blocks: list[ContentBlock] = Field(default_factory=list)
    evidence_refs: list[str] = Field(default_factory=list)
    footnote_citations: list[str] = Field(default_factory=list)
    speaker_notes: str = ""
    presentation_script: str = ""  # Verbatim oral script for a first-time presenter
    knowledge_deep_dive: str = ""  # Plain-language + technical explanation of concepts/math behind this slide
    delivery_tips: str = ""  # Stage/pacing/pointer cues for presenting this slide smoothly
    estimated_seconds: int = 75
    progressive_steps: list[str] = Field(default_factory=list)
    reveal_mode: Literal["none", "by_block", "by_paragraph"] = "none"
    include_in_poster: bool = True
    poster_priority: int = 2  # 1 = high, 2 = medium, 3 = low


class DeckMeta(BaseModel):
    title: str
    subtitle: str = ""
    authors: list[str] = Field(default_factory=list)
    affiliation: str = ""
    venue_or_date: str = ""
    genre: GenreId = "phd-defense"
    audience: str = "domain-committee"
    duration_minutes: float = 20.0
    language: Literal["zh-CN", "en-US"] = "zh-CN"
    theme_id: str = "klein-academic"
    template_pptx: str | None = None
    touying_mode: Literal["bundled", "universe"] = "bundled"
    aspect_ratio: Literal["16:9", "4:3"] = "16:9"
    default_reveal_mode: Literal["none", "by_block", "by_paragraph"] = "none"
    chrome_style: Literal["editorial", "university_header"] = "editorial"
    header_institution: str = ""


class NarrativeArc(BaseModel):
    central_question: str = ""
    thesis_statement: str = ""
    storyline_overview: str = ""  # Macro logic, pacing, and narrative coaching for a newcomer presenter
    core_contributions: list[str] = Field(default_factory=list)
    sections: list[SectionSpec] = Field(default_factory=list)
    prerequisite_glossary: list[GlossaryTerm] = Field(default_factory=list)
    anticipated_qa: list[QaEntry] = Field(default_factory=list)
    drop_list: list[DropDecision] = Field(default_factory=list)


class PresentationIR(BaseModel):
    ir_version: str = IR_SCHEMA_VERSION
    deck_id: str
    meta: DeckMeta
    narrative_arc: NarrativeArc = Field(default_factory=NarrativeArc)
    units: list[PresentationUnit] = Field(default_factory=list)

    def total_main_seconds(self) -> int:
        return sum(u.estimated_seconds for u in self.units if u.role != "backup")


# ==================== Build, Visual & Audit Contracts ====================


class VisualAsset(BaseModel):
    asset_id: str
    engine: str
    png_path: str
    svg_path: str | None = None
    omml_xml: str | None = None
    width_px: int = 0
    height_px: int = 0
    caption: str = ""
    metadata: dict[str, Any] = Field(default_factory=dict)


class BuildArtifact(BaseModel):
    target: TargetFormat
    output_path: str
    source_path: str | None = None
    slide_count: int = 0
    warnings: list[str] = Field(default_factory=list)
    metadata: dict[str, Any] = Field(default_factory=dict)


class AuditIssue(BaseModel):
    severity: Literal["error", "warn", "info"]
    code: str
    unit_id: str = ""
    slide_index: int | None = None
    owning_layer: Literal["ir", "visual", "layout", "ooxml", "fact", "office_com"] = "layout"
    message: str
    fix_hint: str = ""


class AuditReport(BaseModel):
    passed: bool
    score: int = 100
    target: str = "pptx"
    issues: list[AuditIssue] = Field(default_factory=list)
    metrics: dict[str, Any] = Field(default_factory=dict)


class DeckSummary(BaseModel):
    deck_id: str
    title: str
    genre: str
    theme_id: str
    unit_count: int
    main_count: int
    backup_count: int
    estimated_minutes: float
    evidence_count: int
    artifacts: dict[str, str] = Field(default_factory=dict)
    snapshots: dict[str, list[str]] = Field(default_factory=dict)
    last_audit_passed: bool | None = None
    last_audit_score: int | None = None
    updated_at: float = 0.0
