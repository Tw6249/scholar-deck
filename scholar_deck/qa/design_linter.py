"""Deterministic Academic Aesthetic, Fact-Grounding & Windows Office Overflow Design Linter (Port 4)."""
from __future__ import annotations

import re
from pathlib import Path

from ..bridges.windows_bridge import WindowsPowerPointBridge
from ..models import AuditIssue, AuditReport, EvidenceGraph, PresentationIR, ThemePack
from ..themes import BUILTIN_THEMES, contrast_ratio
from ..visuals.figure_prep import analyze_figure_slide_readiness
from .ooxml_validator import inspect_pptx_layout_metrics, validate_pptx_file

_GENERIC_TOPIC_TITLES = frozenset(
    {
        "introduction",
        "background",
        "motivation",
        "method",
        "methodology",
        "approach",
        "experiments",
        "results",
        "evaluation",
        "ablation",
        "discussion",
        "conclusion",
        "future work",
        "overview",
        "summary",
        "引言",
        "研究背景",
        "方法",
        "核心方法",
        "实验",
        "实验结果",
        "消融实验",
        "讨论",
        "总结",
        "结论",
    }
)


_RAW_MATH_PATTERNS = [
    # Unicode math subscripts/superscripts or Greek math symbols left outside $...$
    re.compile(r"[α-ωΑ-ΩλμσΣΔ∇∂∀∃∈∉≤≥≠≈∞][₀-₉⁰-⁹ⁱʲⁿᵏ]*"),
    re.compile(r"(?<![A-Za-z0-9_])[a-zA-Z][₀-₉⁰-⁹ⁱʲ]+"),
    # Raw ASCII LaTeX-style complexity or exponent outside $...$ (e.g. O(N^2), O(d_i), x^2)
    re.compile(r"\bO\([^)]*[_^][^)]*\)"),
    re.compile(r"(?<![A-Za-z0-9_])[a-zA-Z]\^\{?-?[0-9a-zA-Z/]+\}?"),
    # Bare single-letter or Greek math subscripts left outside $...$ (e.g. r_com, W_peak, λ_req)
    re.compile(r"(?<![A-Za-z0-9_/\\])(?:[α-ωΑ-Ω]|[a-zA-Z])_[a-zA-Z0-9]{1,6}(?![A-Za-z0-9_])"),
]

_LATEX_LEAK_PATTERNS = [
    re.compile(r"\\(?:mapsto|dagger|ddagger|lambda|alpha|beta|gamma|delta|epsilon|rho|sigma|omega|nabla|partial|frac|hat|dot|bar|tilde|vec|sum|int|leq|geq|neq|approx|equiv|times|cdot|mathbb|mathcal|mathbf|mathrm|boldsymbol)\b"),
    re.compile(r"\^\{?(?:dagger|ddagger)\}?"),
    re.compile(r"\bmapsto\b"),
]

_CN_COUNT_WORDS = {
    "两": 2, "二": 2, "双": 2, "2": 2,
    "三": 3, "3": 3,
    "四": 4, "4": 4,
    "五": 5, "5": 5,
}
_COUNT_CLAIM_RE = re.compile(r"([两二双三四五2345])(?:重|大|类|项|条)(?:难题|挑战|瓶颈|约束|创新|痛点|支柱|机制|问题)")
_ACHIEVEMENT_KEYWORDS = ("研究成果", "科研成果", "发表论文", "学术成果", "代表性论文", "专利", "科研项目", "publications", "achievements")
_COVER_PLACEHOLDER_PATTERNS = (
    "博士学位论文候选人",
    "硕士学位论文候选人",
    "答辩人姓名",
    "导师姓名",
    "candidate name",
    "your name",
    "author name",
    "university name",
    "insert title",
)

_THESIS_REF_CITE_PATTERNS: tuple[tuple[str, str, re.Pattern[str]], ...] = (
    ("fig", "图", re.compile(r"(?:图\s*|Fig(?:ure|\.)?\s*)(\d+\.\d+)(?:\s*[–—~-]\s*(\d+\.\d+))?")),
    ("tab", "表", re.compile(r"(?:表\s*|Table\s*)(\d+\.\d+)(?:\s*[–—~-]\s*(\d+\.\d+))?")),
    ("thm", "定理", re.compile(r"(?:定理\s*|Theorem\s*)(\d+\.\d+)(?:\s*[–—~-]\s*(\d+\.\d+))?")),
    ("prop", "命题", re.compile(r"(?:命题\s*|Proposition\s*)(\d+\.\d+)(?:\s*[–—~-]\s*(\d+\.\d+))?")),
    ("lem", "引理", re.compile(r"(?:引理\s*|Lemma\s*)(\d+\.\d+)(?:\s*[–—~-]\s*(\d+\.\d+))?")),
    ("cor", "推论", re.compile(r"(?:推论\s*|Corollary\s*)(\d+\.\d+)(?:\s*[–—~-]\s*(\d+\.\d+))?")),
    ("eq", "式", re.compile(r"(?:式\s*\(|Eq\.\s*\()(\d+\.\d+)\)(?:\s*[–—~-]\s*\(?(\d+\.\d+)\)?)?")),
)


def _find_latex_leaks_outside_dollars(text: str) -> list[str]:
    if not text:
        return []
    stripped = re.sub(r"\$[^$\n]+\$", " ", text)
    hits: list[str] = []
    for pat in _LATEX_LEAK_PATTERNS:
        for m in pat.finditer(stripped):
            tok = m.group(0).strip()
            if tok and tok not in hits:
                hits.append(tok)
    return hits


def _find_raw_math_outside_dollars(text: str) -> list[str]:
    if not text:
        return []
    stripped = re.sub(r"\$[^$\n]+\$", " ", text)
    hits: list[str] = []
    for pat in _RAW_MATH_PATTERNS:
        for m in pat.finditer(stripped):
            tok = m.group(0).strip()
            if tok and tok not in hits:
                hits.append(tok)
    return hits


# Commercial/marketing pitch buzzwords that MUST NEVER appear in scholarly presentations
_COMMERCIAL_HYPE_TERMS = (
    "赋能",
    "抓手",
    "闭环生态",
    "降本增效",
    "弯道超车",
    "颠覆性",
    "革命性",
    "重塑行业",
    "战略布局",
    "商业价值",
    "全链路",
    "颗粒度",
    "组合拳",
    "打法",
    "生态位",
    "赛道",
    "痛点爆破",
    "一举破局",
    "全面领先",
    "遥遥领先",
    "引爆",
    "game-changer",
    "disruptive",
    "revolutionary",
    "synergy",
    "unlock value",
    "supercharge",
    "next-gen",
    "best-in-class",
    "cutting-edge solution",
)

_LIMITATION_KEYWORDS = (
    "局限",
    "假设",
    "边界",
    "不足",
    "失效",
    "失败",
    "挑战",
    "未来",
    "开放问题",
    "条件",
    "limitation",
    "assumption",
    "failure",
    "future work",
    "open problem",
    "trade-off",
    "caveat",
    "scope",
)


def _find_commercial_hype(text: str) -> list[str]:
    low = str(text or "").lower()
    if not low:
        return []
    return [term for term in _COMMERCIAL_HYPE_TERMS if term in low]


def _unit_prose_fields(unit) -> list[str]:
    fields: list[str] = [unit.assertion, unit.subtitle, unit.question_hook, unit.transition_cue]
    for b in unit.blocks:
        if b.type == "code":
            continue
        fields.extend([b.title, b.body, b.caption, b.env_label, b.proof_sketch, b.algo_inputs, b.algo_outputs])
        fields.extend(b.steps)
        for it in b.items:
            if isinstance(it, dict):
                fields.extend([str(it.get("claim", "")), str(it.get("detail", "")), str(it.get("label", "")), str(it.get("value", "")), str(it.get("delta", ""))])
            else:
                fields.append(str(it))
        for h in b.headers:
            fields.append(str(h))
        for r in b.rows:
            fields.extend(str(c) for c in r)
        for k, v in (b.highlight_terms or {}).items():
            fields.append(str(v))
    return [f for f in fields if f]


def _visible_len(text: str) -> int:
    """Measures visible character length after stripping raw LaTeX command boilerplate (so math isn't unfairly penalized)."""
    s = str(text or "")
    s = re.sub(r"\\(?:mathrm|mathbf|mathcal|mathbb|text|tilde|hat|bar|vec|dot)\{([^}]*)\}", r"\1", s)
    s = re.sub(r"\\[A-Za-z]+", "x", s)
    s = re.sub(r"[\$\{\}\^_\\]", "", s)
    return len(s)


def _unit_text_chars(unit) -> int:
    total = _visible_len(unit.assertion)
    for b in unit.blocks:
        total += _visible_len(b.title) + _visible_len(b.body) + _visible_len(b.caption) + _visible_len(b.env_label) + _visible_len(b.proof_sketch)
        total += sum(_visible_len(s) for s in b.steps)
        for it in b.items:
            if isinstance(it, dict):
                total += _visible_len(str(it.get("claim", ""))) + _visible_len(str(it.get("detail", ""))) + _visible_len(str(it.get("label", "")))
            else:
                total += _visible_len(str(it))
        for r in b.rows:
            total += sum(_visible_len(str(c)) for c in r)
    return total


class AcademicDesignCritic:
    """Port 4 implementation: checks WCAG AA contrast, Assertion-Evidence titles, cognitive density, layout rhythm, evidence grounding, OOXML validity & real Windows PowerPoint COM overflow."""

    critic_id = "academic-design-linter"

    def __init__(self, *, bridge: WindowsPowerPointBridge | None = None, check_com_overflow: bool = True) -> None:
        self._bridge = bridge or WindowsPowerPointBridge()
        self._check_com_overflow = check_com_overflow

    def evaluate(
        self,
        ir: PresentationIR,
        evidence: EvidenceGraph | None,
        artifact_path: Path | None,
        theme: ThemePack | None = None,
    ) -> AuditReport:
        issues: list[AuditIssue] = []
        active_theme = theme or BUILTIN_THEMES.get(ir.meta.theme_id) or BUILTIN_THEMES["klein-academic"]
        tokens = active_theme.tokens

        # 1. Theme WCAG AA contrast check (>= 4.5:1)
        fg_ratio = contrast_ratio(tokens.fg, tokens.bg)
        muted_ratio = contrast_ratio(tokens.muted, tokens.bg)
        if fg_ratio < 4.5:
            issues.append(
                AuditIssue(
                    severity="error",
                    code="CONTRAST_FG_FAIL",
                    owning_layer="layout",
                    message=f"Primary text contrast {fg_ratio:.2f}:1 is below WCAG AA (4.5:1).",
                    fix_hint="Darken fg or lighten bg in ThemeTokens.",
                )
            )
        if muted_ratio < 4.5:
            issues.append(
                AuditIssue(
                    severity="warn",
                    code="CONTRAST_MUTED_LOW",
                    owning_layer="layout",
                    message=f"Muted text contrast {muted_ratio:.2f}:1 is below WCAG AA (4.5:1).",
                )
            )

        # 2. Time budget calibration
        est_min = ir.total_main_seconds() / 60.0
        if ir.meta.duration_minutes > 0 and est_min > ir.meta.duration_minutes * 1.18:
            issues.append(
                AuditIssue(
                    severity="warn",
                    code="DURATION_OVERRUN",
                    owning_layer="ir",
                    message=f"Estimated main talk duration ({est_min:.1f} min) exceeds target ({ir.meta.duration_minutes:.1f} min) by >18%.",
                    fix_hint="Move secondary derivations or dense ablations to role='backup'.",
                )
            )

        # 3. Deliberate omission discipline & narrative scaffolding checks
        if len(ir.units) >= 6 and not ir.narrative_arc.drop_list:
            issues.append(
                AuditIssue(
                    severity="info",
                    code="DROP_LIST_EMPTY",
                    owning_layer="ir",
                    message="narrative_arc.drop_list is empty; explicitly record omitted details or backup deferrals to prove intentional curation.",
                )
            )
        main_units_list = [u for u in ir.units if u.role == "main"]
        is_univ_header = getattr(ir.meta, "chrome_style", "editorial") == "university_header"
        if len(main_units_list) >= 4 and not is_univ_header:
            hooks_present = sum(1 for u in main_units_list if u.question_hook.strip())
            if not ir.narrative_arc.central_question.strip() or hooks_present < max(1, len(main_units_list) // 2):
                issues.append(
                    AuditIssue(
                        severity="info",
                        code="WEAK_NARRATIVE_GUIDANCE",
                        owning_layer="ir",
                        message=f"Audience guidance is sparse (central_question={'set' if ir.narrative_arc.central_question.strip() else 'missing'}, question_hook={hooks_present}/{len(main_units_list)} main slides).",
                        fix_hint="Set narrative_arc.central_question and per-slide question_hook / transition_cue so the audience follows the story arc effortlessly.",
                    )
                )

        # 4. Slide-level academic checks (anti-commercial guardrails + scholarly rigor)
        known_ev = evidence.all_evidence_ids() if evidence else set()
        ref_catalog = (evidence.ref_catalog if evidence else None) or {}
        catalog_by_kind: dict[str, set[str]] = {}
        for rec in ref_catalog.values():
            k = str(rec.get("kind", "")).strip()
            n = str(rec.get("number", "")).strip()
            if k and n:
                catalog_by_kind.setdefault(k, set()).add(n)

        # Cover metadata placeholder guard
        meta_blob = " ".join([ir.meta.title, ir.meta.subtitle, ir.meta.affiliation, *ir.meta.authors]).lower()
        for ph in _COVER_PLACEHOLDER_PATTERNS:
            if ph in meta_blob:
                issues.append(
                    AuditIssue(
                        severity="warn",
                        code="PLACEHOLDER_COVER_FIELD",
                        slide_index=1,
                        owning_layer="ir",
                        message=f"Cover metadata contains unfinished placeholder text '{ph}'.",
                        fix_hint="Fill real author name, institution, advisor, and date in ir.meta.",
                    )
                )
                break

        prev_layouts: list[str] = []
        max_chars_budget = 260 if ir.meta.genre == "conference-oral" else (420 if (ir.meta.genre == "phd-defense" and is_univ_header) else (320 if ir.meta.genre == "phd-defense" else 440))
        is_academic_genre = ir.meta.genre in {"phd-defense", "lab-meeting", "conference-oral", "paper-reading"}
        kpi_grid_slides = 0
        has_limitations_discussion = False
        has_achievements_slide = False

        for idx, u in enumerate(ir.units, start=1):
            # Assertion-Evidence title check on main slides
            if u.role == "main":
                clean_t = re.sub(r"^[\d.\s:：·-]+", "", u.assertion.strip()).lower()
                if clean_t in _GENERIC_TOPIC_TITLES or len(u.assertion.strip()) < 6:
                    issues.append(
                        AuditIssue(
                            severity="warn",
                            code="WEAK_TOPIC_TITLE",
                            unit_id=u.id,
                            slide_index=idx,
                            owning_layer="ir",
                            message=f"Slide {idx} ('{u.assertion}') uses a generic topic label instead of a declarative Assertion takeaway.",
                            fix_hint="Rewrite assertion as a 1-sentence conclusion proved by the slide's visual evidence.",
                        )
                    )
                if len(u.assertion) > 96:
                    issues.append(
                        AuditIssue(
                            severity="warn",
                            code="ASSERTION_TOO_LONG",
                            unit_id=u.id,
                            slide_index=idx,
                            owning_layer="ir",
                            message=f"Slide {idx} assertion has {len(u.assertion)} chars; may wrap beyond 2 lines.",
                            fix_hint="Tighten assertion to <= 38 CJK chars or <= 85 English chars.",
                        )
                    )
                stripped_t = u.assertion.strip()
                if stripped_t.endswith((".", "。")) and not stripped_t.endswith("..."):
                    issues.append(
                        AuditIssue(
                            severity="info",
                            code="TITLE_TRAILING_PERIOD",
                            unit_id=u.id,
                            slide_index=idx,
                            owning_layer="ir",
                            message=f"Slide {idx} assertion ends with a trailing period ('{stripped_t[-1]}').",
                            fix_hint="Omit trailing periods on slide headlines for crisp editorial typography.",
                        )
                    )

                # Cognitive density check (prevent walls of text; allow structured literature/question matrices slightly higher budget)
                chars = _unit_text_chars(u)
                eff_budget = max_chars_budget + 180 if u.layout_intent in {"timeline_plus_5grid", "table_plus_2x2"} else max_chars_budget
                if chars > eff_budget:
                    issues.append(
                        AuditIssue(
                            severity="warn",
                            code="HIGH_TEXT_DENSITY",
                            unit_id=u.id,
                            slide_index=idx,
                            owning_layer="ir",
                            message=f"Slide {idx} has {chars} text chars (budget {max_chars_budget} for {ir.meta.genre}).",
                            fix_hint="Move details to speaker_notes or replace prose with a chart/diagram.",
                        )
                    )

                # Layout monotony check (skip uniform figure_left_bullets_right backbone in university_header defense mode)
                prev_layouts.append(u.layout_intent)
                if (
                    len(prev_layouts) >= 3
                    and prev_layouts[-1] == prev_layouts[-2] == prev_layouts[-3]
                    and not (is_univ_header and u.layout_intent == "figure_left_bullets_right")
                ):
                    issues.append(
                        AuditIssue(
                            severity="info",
                            code="MONOTONOUS_LAYOUT",
                            unit_id=u.id,
                            slide_index=idx,
                            owning_layer="layout",
                            message=f"Slides {idx-2}–{idx} repeat '{u.layout_intent}' 3 times consecutively.",
                            fix_hint="Vary visual rhythm (e.g., metrics_grid, full_visual_evidence, two_column_compare).",
                        )
                    )

                # Check every main slide carries visual or structured evidence (not pure empty bullets)
                has_visual = (u.layout_intent in {"grid_2x2", "timeline_plus_5grid", "table_plus_2x2"}) or any(b.type in {"visual_ref", "chart_spec", "diagram_spec", "table", "formula", "theorem", "algorithm", "code", "metric_callouts"} for b in u.blocks)
                if not has_visual and u.page_job not in {"agenda", "contributions", "discussion_questions", "next_steps"}:
                    issues.append(
                        AuditIssue(
                            severity="warn",
                            code="TEXT_ONLY_SLIDE",
                            unit_id=u.id,
                            slide_index=idx,
                            owning_layer="visual",
                            message=f"Slide {idx} has no visual/table/formula/theorem/algorithm/code evidence.",
                            fix_hint="Pair the assertion with a chart, diagram, formula, theorem, algorithm, table, or annotated source figure.",
                        )
                    )

                if u.layout_intent == "metrics_grid":
                    kpi_grid_slides += 1
                if is_academic_genre and any(b.type == "table" for b in u.blocks) and not u.footnote_citations:
                    issues.append(
                        AuditIssue(
                            severity="info",
                            code="MISSING_EVIDENCE_CITATION",
                            unit_id=u.id,
                            slide_index=idx,
                            owning_layer="fact",
                            message=f"Slide {idx} presents a comparison table without footnote_citations.",
                            fix_hint="Cite baseline papers or dataset sources in footnote_citations to preserve scholarly attribution.",
                        )
                    )

            # Check table, bullet, media & print-figure quality bounds
            for b in u.blocks:
                if b.type == "key_points":
                    if len(b.items) > 6:
                        issues.append(
                            AuditIssue(
                                severity="warn",
                                code="TOO_MANY_BULLETS",
                                unit_id=u.id,
                                slide_index=idx,
                                owning_layer="ir",
                                message=f"Slide {idx} has {len(b.items)} bullet items (>6).",
                                fix_hint="Trim to 3–5 high-signal takeaways and move overflow to speaker_notes.",
                            )
                        )
                    # Check headline count-vs-items consistency (e.g. '四重难题' with only 3 cards!)
                    if u.role == "main" and len(u.blocks) <= 2:
                        cm = _COUNT_CLAIM_RE.search(u.assertion)
                        if cm:
                            claimed_n = _CN_COUNT_WORDS.get(cm.group(1))
                            if claimed_n and 2 <= claimed_n <= 5 and len(b.items) != claimed_n:
                                issues.append(
                                    AuditIssue(
                                        severity="warn",
                                        code="COUNT_MISMATCH_HEADLINE_VS_ITEMS",
                                        unit_id=u.id,
                                        slide_index=idx,
                                        owning_layer="ir",
                                        message=f"Slide {idx} headline claims '{cm.group(0)}' ({claimed_n} items), but key_points has {len(b.items)} items.",
                                        fix_hint="Match item count strictly to headline count (N-to-N structural consistency).",
                                    )
                                )
                    # PhD defense teleprompter discipline: avoid long written-style clauses inside bullets
                    if ir.meta.genre == "phd-defense" and u.role == "main" and not is_univ_header:
                        for it in b.items:
                            detail_s = str(it.get("detail", "") if isinstance(it, dict) else it)
                            if _visible_len(detail_s) > 54:
                                issues.append(
                                    AuditIssue(
                                        severity="info",
                                        code="TELEPROMPTER_CLAUSE_TOO_LONG",
                                        unit_id=u.id,
                                        slide_index=idx,
                                        owning_layer="ir",
                                        message=f"Slide {idx} bullet detail is {_visible_len(detail_s)} visible chars (>54); reads like written prose rather than a crisp oral teleprompter.",
                                        fix_hint="Compress on-slide bullet detail to <= 45 chars and put full prose into presentation_script.",
                                    )
                                )
                                break
                if b.type == "table":
                    max_tbl_rows = 10 if u.role == "backup" else 8
                    if len(b.rows) > max_tbl_rows or len(b.headers) > 7:
                        issues.append(
                            AuditIssue(
                                severity="warn",
                                code="DENSE_TABLE",
                                unit_id=u.id,
                                slide_index=idx,
                                owning_layer="ir",
                                message=f"Slide {idx} table ({len(b.rows)}x{len(b.headers)}) is too dense for live projection.",
                                fix_hint="Keep <= 6 key rows / <= 6 columns and highlight Ours.",
                            )
                        )
                    # Check unannotated dagger/asterisk footnote markers in table cells (e.g. 0.490† without explanation)
                    tbl_blob = " ".join(str(c) for r in b.rows for c in r)
                    foot_blob = " ".join(u.footnote_citations) + " " + b.caption
                    for sym in ("†", "‡", r"\dagger"):
                        if sym in tbl_blob and sym not in foot_blob and "†" not in foot_blob:
                            issues.append(
                                AuditIssue(
                                    severity="warn",
                                    code="UNANNOTATED_TABLE_MARKER",
                                    unit_id=u.id,
                                    slide_index=idx,
                                    owning_layer="fact",
                                    message=f"Slide {idx} table uses special caveat marker '{sym}' without explaining it in footnote_citations.",
                                    fix_hint="Explicitly define every table marker (e.g. '† 存在严重安全违反，不可直接比较') in footnote_citations.",
                                )
                            )
                            break
                    # Check narrow table header overwrap risk
                    if len(b.headers) >= 5 and any(_visible_len(str(h)) >= 7 for h in b.headers[1:]):
                        issues.append(
                            AuditIssue(
                                severity="info",
                                code="TABLE_HEADER_OVERWRAP_RISK",
                                unit_id=u.id,
                                slide_index=idx,
                                owning_layer="layout",
                                message=f"Slide {idx} has {len(b.headers)} columns with long headers; may wrap awkwardly.",
                                fix_hint="Use concise 2–5 char column headers (e.g. '成功率', '耗时(ms)').",
                            )
                        )
                if b.type == "theorem":
                    has_qed_char = any(ch in (b.body or "") for ch in ("□", "■", "∎"))
                    if (has_qed_char or b.show_qed) and not (b.proof_sketch or "").strip():
                        issues.append(
                            AuditIssue(
                                severity="warn",
                                code="UNPROVED_QED_SYMBOL",
                                unit_id=u.id,
                                slide_index=idx,
                                owning_layer="ir",
                                message=f"Slide {idx} theorem '{b.env_label or b.title}' displays a Q.E.D. box (□) without an accompanying proof.",
                                fix_hint="Remove □ / set show_qed=False unless a proof sketch is explicitly presented.",
                            )
                        )
                if b.type == "visual_ref" and b.asset_path:
                    p = Path(b.asset_path)
                    if p.is_absolute() and not p.is_file():
                        issues.append(
                            AuditIssue(
                                severity="error",
                                code="MISSING_VISUAL_ASSET",
                                unit_id=u.id,
                                slide_index=idx,
                                owning_layer="visual",
                                message=f"Slide {idx} references missing image: {b.asset_path}",
                            )
                        )
                    elif p.is_file() and p.suffix.lower() not in {".mp4", ".mov", ".webm", ".gif"} and u.role == "main":
                        readiness = analyze_figure_slide_readiness(p)
                        if readiness.get("print_multigrid_risk") and len(u.blocks) >= 2:
                            issues.append(
                                AuditIssue(
                                    severity="warn",
                                    code="UNSPLIT_MULTIPANEL_PRINT_FIG",
                                    unit_id=u.id,
                                    slide_index=idx,
                                    owning_layer="visual",
                                    message=f"Slide {idx} places a dense multi-panel print figure ({len(readiness['subpanel_tags'])} panels: {readiness['subpanel_tags']}) into a split layout.",
                                    fix_hint="Split/crop key subpanels with figure_prep.compose_horizontal_subpanels or re-plot widescreen for 16:9 projection.",
                                )
                            )

            # Anti-commercial hype language check + limitations coverage tracking
            prose_fields = _unit_prose_fields(u)
            hype_hits: list[str] = []
            for txt in prose_fields:
                low_txt = txt.lower()
                if any(kw in low_txt for kw in _LIMITATION_KEYWORDS):
                    has_limitations_discussion = True
                if any(kw in low_txt for kw in _ACHIEVEMENT_KEYWORDS):
                    has_achievements_slide = True
                for hit in _find_commercial_hype(txt):
                    if hit not in hype_hits:
                        hype_hits.append(hit)
            if hype_hits and is_academic_genre:
                issues.append(
                    AuditIssue(
                        severity="warn",
                        code="COMMERCIAL_HYPE_LANGUAGE",
                        unit_id=u.id,
                        slide_index=idx,
                        owning_layer="ir",
                        message=f"Slide {idx} uses commercial/marketing buzzwords unsuitable for academic talks: {', '.join(hype_hits[:4])}",
                        fix_hint="Replace marketing jargon with precise, falsifiable scholarly phrasing (conditions, bounds, mechanisms).",
                    )
                )

            # Unrendered LaTeX command leak check (severe: e.g. \mapsto, ^{dagger} leaking as plain text)
            latex_leaks: list[str] = []
            for txt in [*prose_fields, *u.footnote_citations]:
                for hit in _find_latex_leaks_outside_dollars(txt):
                    if hit not in latex_leaks:
                        latex_leaks.append(hit)
            if latex_leaks:
                issues.append(
                    AuditIssue(
                        severity="error",
                        code="LATEX_LEAK_IN_TEXT",
                        unit_id=u.id,
                        slide_index=idx,
                        owning_layer="ir",
                        message=f"Slide {idx} contains unrendered LaTeX syntax outside $...$: {', '.join(latex_leaks[:5])}",
                        fix_hint="Wrap math expressions cleanly in $...$ so both OMML and Typst compile them natively.",
                    )
                )

            # Raw text math check (ensure inline formulas use $...$ for native OMML / Typst rendering)
            raw_math_hits: list[str] = []
            for txt in [*prose_fields, *u.footnote_citations]:
                for hit in _find_raw_math_outside_dollars(txt):
                    if hit not in raw_math_hits:
                        raw_math_hits.append(hit)
            if raw_math_hits:
                preview = ", ".join(raw_math_hits[:5])
                issues.append(
                    AuditIssue(
                        severity="warn",
                        code="RAW_ASCII_MATH_IN_TEXT",
                        unit_id=u.id,
                        slide_index=idx,
                        owning_layer="ir",
                        message=f"Slide {idx} contains raw plain-text math outside $...$: {preview}",
                        fix_hint="Wrap all inline mathematical symbols/expressions in $...$ so PPTX emits native inline OMML (<a14:m>) and Typst renders native math.",
                    )
                )

            # Ground-truth thesis numbering cross-verification (eliminates figure/table/theorem/equation hallucinations!)
            if catalog_by_kind:
                all_cite_text = "\n".join([*prose_fields, *u.footnote_citations])
                seen_bad_refs: set[str] = set()
                for ref_kind, cn_label, pat in _THESIS_REF_CITE_PATTERNS:
                    valid_nums = catalog_by_kind.get(ref_kind)
                    if not valid_nums:
                        continue
                    for m in pat.finditer(all_cite_text):
                        endpoints = [g for g in (m.group(1), m.group(2)) if g]
                        for num in endpoints:
                            if num not in valid_nums:
                                bad_key = f"{ref_kind}:{num}"
                                if bad_key in seen_bad_refs:
                                    continue
                                seen_bad_refs.add(bad_key)
                                chap = num.split(".")[0]
                                chap_valid = sorted(
                                    (v for v in valid_nums if v.startswith(chap + ".")),
                                    key=lambda s: [int(x) if x.isdigit() else 0 for x in s.split(".")],
                                )
                                avail_hint = (
                                    f"Valid ch.{chap} {cn_label}: {', '.join(chap_valid[:8])}"
                                    if chap_valid
                                    else f"No ch.{chap} {cn_label} recorded in source catalog."
                                )
                                issues.append(
                                    AuditIssue(
                                        severity="error",
                                        code="UNVERIFIED_THESIS_NUMBER",
                                        unit_id=u.id,
                                        slide_index=idx,
                                        owning_layer="fact",
                                        message=f"Slide {idx} cites non-existent '{cn_label} {num}' not found in ingested thesis catalog. {avail_hint}",
                                        fix_hint="Cross-check exact thesis numbering in evidence.json ref_catalog and fix citation/caption.",
                                    )
                                )

            # Evidence grounding check
            if known_ev:
                for ref in u.evidence_refs:
                    if ref not in known_ev:
                        issues.append(
                            AuditIssue(
                                severity="warn",
                                code="UNKNOWN_EVIDENCE_REF",
                                unit_id=u.id,
                                slide_index=idx,
                                owning_layer="fact",
                                message=f"Slide {idx} references unknown evidence_id '{ref}'.",
                                fix_hint="Bind only to real evidence_ids from evidence.json.",
                            )
                        )

        # 4b. Deck-level scholarly discipline checks (prevent commercial KPI spam & missing limitations)
        if is_academic_genre and kpi_grid_slides > 1:
            issues.append(
                AuditIssue(
                    severity="warn",
                    code="TOO_MANY_KPI_VANITY_SLIDES",
                    owning_layer="layout",
                    message=f"Deck uses metrics_grid {kpi_grid_slides} times; excessive big-number KPI dashboards feel like a commercial pitch.",
                    fix_hint="Reserve metrics_grid for at most 1 concise synthesis slide; use theorem, algorithm, Booktabs tables, or real plots instead.",
                )
            )
        if is_academic_genre and len(main_units_list) >= 8 and not has_limitations_discussion:
            issues.append(
                AuditIssue(
                    severity="info",
                    code="MISSING_LIMITATIONS_OR_SCOPE",
                    owning_layer="ir",
                    message="Academic talk does not explicitly state assumptions, limitations, failure modes, or open boundaries.",
                    fix_hint="Include explicit assumptions/limitations or open problems to reflect scholarly rigor.",
                )
            )
        if ir.meta.genre == "phd-defense" and len(main_units_list) >= 12 and not has_achievements_slide:
            issues.append(
                AuditIssue(
                    severity="info",
                    code="MISSING_ACHIEVEMENTS_SLIDE",
                    owning_layer="ir",
                    message="PhD defense deck has no dedicated Research Achievements / Publications slide.",
                    fix_hint="Add a concise '攻读博士学位期间科研成果与参与项目' slide between Limitations and Closing.",
                )
            )

        # 5. OOXML validation (native + ISO-29500 XSD), cross-slide layout consistency & Windows PowerPoint COM real text overflow
        com_overflows: list[dict] = []
        pptx_metrics: dict[str, object] = {}
        if artifact_path and artifact_path.is_file() and artifact_path.suffix.lower() == ".pptx":
            orig_tpl = Path(ir.meta.template_pptx) if ir.meta.template_pptx and Path(ir.meta.template_pptx).is_file() else None
            issues.extend(validate_pptx_file(artifact_path, original_template=orig_tpl, run_xsd=True))
            pptx_metrics = inspect_pptx_layout_metrics(artifact_path)

            # Cross-slide title consistency check (absorbed from Claude Code pptx skill)
            title_ys = pptx_metrics.get("title_positions") or []
            if len(title_ys) >= 3:
                distinct_ys = sorted({round(y, 2) for _, y in title_ys})
                # Allow up to 2 canonical y-anchors (with question_hook vs without question_hook)
                if len(distinct_ys) > 2:
                    issues.append(
                        AuditIssue(
                            severity="warn",
                            code="CROSS_SLIDE_TITLE_DRIFT",
                            owning_layer="layout",
                            message=f"Content slide titles drift across {len(distinct_ys)} vertical anchors ({distinct_ys} in).",
                            fix_hint="Keep title y-positions consistent across slides of the same type.",
                        )
                    )

            # Minimum readable font floor check (absorbed from Claude Code pptx skill)
            for s_num, sz_pt, preview_txt in (pptx_metrics.get("low_font_slides") or [])[:5]:
                issues.append(
                    AuditIssue(
                        severity="warn",
                        code="MIN_FONT_SIZE_VIOLATION",
                        slide_index=int(s_num),
                        owning_layer="layout",
                        message=f"Slide {s_num} has tiny body text ({sz_pt:.1f}pt < 9.5pt): '{preview_txt}'",
                        fix_hint="Increase font size or split dense content across slides rather than shrinking below readable floor.",
                    )
                )

            if self._check_com_overflow:
                com_overflows = self._bridge.inspect_overflow(artifact_path)
                for ov in com_overflows:
                    issues.append(
                        AuditIssue(
                            severity="error" if ov["overflow_pt"] > 18.0 else "warn",
                            code="OFFICE_COM_OVERFLOW",
                            slide_index=int(ov["slide_index"]),
                            owning_layer="office_com",
                            message=f"PowerPoint COM detected {ov['kind']} (+{ov['overflow_pt']}pt) in '{ov['shape_name']}': {ov['preview']}",
                            fix_hint="Shorten text or split content across slides.",
                        )
                    )

        errors = [i for i in issues if i.severity == "error"]
        warns = [i for i in issues if i.severity == "warn"]
        score = max(0, 100 - len(errors) * 18 - len(warns) * 5)
        return AuditReport(
            passed=len(errors) == 0,
            score=score,
            target=artifact_path.suffix.lstrip(".") if artifact_path else "ir",
            issues=issues,
            metrics={
                "slide_count": len(ir.units),
                "main_slide_count": len([u for u in ir.units if u.role != "backup"]),
                "backup_slide_count": len([u for u in ir.units if u.role == "backup"]),
                "estimated_minutes": round(est_min, 1),
                "fg_contrast_ratio": round(fg_ratio, 2),
                "com_overflow_count": len(com_overflows),
                "ref_catalog_entries": len(ref_catalog),
                "pptx_sections": pptx_metrics.get("sections", []) if pptx_metrics else [],
                "min_font_pt": pptx_metrics.get("min_font_pt") if pptx_metrics else None,
                "error_count": len(errors),
                "warn_count": len(warns),
            },
        )
