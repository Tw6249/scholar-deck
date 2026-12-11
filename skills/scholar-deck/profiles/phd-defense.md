# Genre Profile: PhD / Master Thesis Defense (博士 / 硕士学位答辩)

## Audience & Stakes
- **Audience**: Thesis committee (5–7 professors: 1–2 direct sub-field specialists + 3–5 broad domain experts holding your printed thesis).
- **Duration**: Typically 30–35 minutes talk + 15–30 minutes Q&A.
- **Core Objective**: Prove **cohesive system-level problem framing**, **ingenious mathematical/mechanistic insight**, **honest & rock-solid empirical validation**, and **confident oral fluency**—NOT reciting a compressed Word version of the thesis.

## Three-Tier Content Pruning Law
- **Tier 1 — Explain Deeply (~65% of talk time)**: Physical/geometric pain points, 1–2 breakthrough insights per chapter, high-intuition mechanism figures or 10s simulation animations/GIFs, and decisive controlled comparisons.
- **Tier 2 — State Crisp Conclusions (~25% of talk time)**: Formal theorem statements using the **3-Sentence Rule** (*Relaxed Assumption → Deterministic Guarantee → Honest Theoretical Boundary*), algorithm overview, and key experimental settings.
- **Tier 3 — Move Strictly to Backup (0% in main deck, 8–12 `role="backup"` slides)**: Complete Lyapunov/lemma proofs, auxiliary coordinate derivations, giant ablation matrices, secondary hyperparameter sensitivity tables, and full pseudocode. Record every deferral in `narrative_arc.drop_list`.

## Four-Step Theory Translation (Avoid Symbol Walls & Verbal Stumbling)
1. **Physical/Geometric Picture First**: Always open a theoretical chapter with an intuitive mechanism figure (e.g., eigenvalue crossing jump vs. smooth subspace, physical failure mode) before displaying ODEs or optimization formulations.
2. **Human-Language Highlighted Equation**: Never read raw symbols aloud; highlight only the breakthrough term in `highlight_terms` and explain its physical/mathematical role in plain spoken phrasing.
3. **Three-Sentence Theorem (NO Stray `□`)**: Present only *Assumptions Relaxed*, *Guarantee*, and *Boundary/Failure Mode*. Keep `show_qed: false` on main slides unless an explicit proof is shown. Voluntarily disclosing boundaries is a major credibility signal.
4. **One-Sentence Counter-Intuitive Takeaway**: Pair every result plot/table with the underlying mechanism or unexpected ablation finding rather than reading raw table numbers aloud.

## Canonical Arc (30–35 min ≈ 32–36 Clean Slides + 8–12 Backup Slides)
1. **Formal Cover (`cover`)**: Real thesis title, candidate name, advisor, university/school, date, and `central_question` — **NEVER** leave generic placeholders like `"博士学位论文候选人"`.
2. **Physical Dilemma & Research Gaps (2–3 `main` slides)**: Concrete physical scenario → clear N-to-N mapping between headline count and bottom columns (never claim "4 challenges" with 3 cards!) → concise 4-row literature gap table.
3. **Unified Thesis Architecture (1 `main` slide)**: Single crisp roadmap diagram showing how all chapters interlock into one closed scientific loop.
4. **Chapter Cycles (`section_divider` + 4–5 focused `main` slides per chapter)**:
   - Use **PowerPoint native Sections** (automatically emitted from `narrative_arc.sections`) and write explicit **chapter-to-chapter oral transition hooks** in `transition_cue` so transitions feel effortless.
   - Keep **50–80 visible CJK chars per main slide** as a *visual teleprompter* (crisp keyword phrases, never 35-char dense written clauses).
   - Never cram 4 separate experiments or tiny 6-panel print figures onto one slide; split into focused 1-message slides and embed **2–4 short 10s GIF/MP4 videos** (`visual_ref` with `media_type="gif"`/`"video"`) for emergent behaviors.
   - Optionally enable `reveal_mode: "by_block"` (subtle click Fade) on key mechanism/result slides so slides act as natural pacing cues.
5. **Synthesis, Contributions, Limitations & Research Achievements (3–4 `main` slides)**:
   - Core innovations directly answering `central_question` (exact wording consistent with thesis abstract & conclusions — no overclaiming).
   - Honest limitations, engineering boundaries & future work.
   - **Mandatory Achievements Slide (攻读博士学位期间科研成果与参与项目)**: Published/accepted papers, patents, and funded projects.
   - Closing / Acknowledgments with Backup index.
6. **Indexed Q&A Backup Arsenal (`role="backup"`, 8–12 slides)**: Theorem proof sketches, full ablation tables (including equal-budget baselines), parameter sensitivity, and detailed comparison footnotes.

## Slide-Native Figure Discipline (Anti-PDF-Screenshot & Native TikZ Law)
- **Never replace refined thesis TikZ/PGF diagrams with crude Matplotlib cartoons**: If the thesis already contains clean LaTeX/TikZ architecture, data-flow, or coupling diagrams (e.g. unified line-art stylesheets like `block_style.tex`), **extract them directly at 380–400 DPI vector fidelity** or **re-compile a 16:9 widescreen adaptation using XeLaTeX + the thesis's exact TikZ style sheet** — NEVER downgrade them to blocky Matplotlib `FancyBboxPatch` diagrams!
- **Chinese Engineering University Defense Standard (`chrome_style: "university_header"`, `theme_id: "cug-defense-blue"`)**:
  - 100% pure white (`#FFFFFF`) canvas + deep academic blue (`#003366`) university top header bar (~8.5% height) with left institutional badge and right 6-segment minimalist progress bar.
  - **Zero** orange/red self-Q&A `question_hook` lines at the top of slides, **zero** forced bottom 3-column repeating cards, and **zero** oral `transition_cue` strings printed in slide footers (place all oral transition cues strictly in Speaker Notes and Presenter's Guide).
  - **Figure-First Authoring**: Lead content slides with the thesis's single most intuitive full figure (62%–68% left area) paired with 3–4 crisp academic points (`>= 15 pt`) on the right (`figure_left_bullets_right`), preserving complete multi-panel visual narratives (e.g., full convergence & online expansion plots, full eigenvalue trajectory curves).
  - **Strict Symbol & Terminology Hygiene**: Keep horizontal ratios (`10/10`, `5/5`, `E(2)/O(2)`, `1/200`) as horizontal text (never vertical fractions); ban bare LaTeX tokens (`mapsto`, `dagger`, `downarrow`, raw underscores), unproved QED squares (`□`), and leaked meta-prompt phrases (`诚实`, `高光`, `formal_v3`, `Blender`); preserve exact thesis subscripts ($\boldsymbol{L}_{\mathrm{p}}$ vs $\boldsymbol{L}_{\mathrm{c}}$) and canonical terminology (`单特征值/重特征值`, `吸引域`, `安全滤波器`).
- **Pure-White Canvas Matching (`pure-white-academic` / `cug-defense-blue`)**: When embedding pure-white (`#FFFFFF`) academic vector plots/TikZ figures, use `#FFFFFF` canvas so every figure blends seamlessly with zero yellowish/beige box edges.
- **Never paste raw A4 print multi-panel PDFs directly into narrow slide columns**: 4-panel (2×2) and 6-panel (3×2) thesis figures have tiny 7–8pt print typography and awkward tall aspect ratios that become unreadable from the committee table.
- **Four-Tier Slide Visual Strategy**:
  1. **Thesis-native TikZ / single-panel vector source**: Render directly from the original vector `.pdf` (or compiled thesis PDF figure bbox) at 360–400 DPI with whitespace auto-trim (`figure_prep.render_pdf_vector_trimmed`).
  2. **Multi-panel split & horizontal reflow**: Extract only the 1–2 decisive subpanels with `crop_box` and reflow horizontally (`figure_prep.compose_horizontal_subpanels`) to match 16:9 widescreen proportions; split remaining panels onto a second slide or Backup slide.
  3. **XeLaTeX/TikZ widescreen adaptation (for diagrams lacking a widescreen thesis version)**: Re-layout or author new block diagrams using **XeLaTeX + TikZ** matching the thesis's exact line weight, monochrome/institutional blue palette, and math typography.
  4. **Real simulation videos / GIFs**: Embed 10–15s H.264 `.mp4` or animated `.gif` clips for dynamic behaviors (with crisp poster frame + honest scope caption).
- **Read Before Designing**: ALWAYS deep-read EVERY thesis chapter `.tex` and inspect ALL schematic/illustrative figures (not just headline tables) so foundational theory chapters (like Ch2) retain their complete mechanistic figure sequence (e.g. info flow, error coupling, convergence decomposition, and physical geometry schematics).

## Zero-Tolerance Academic Audit Gate
- **100% Thesis Numbering Parity**: Every `图 X.Y`, `表 X.Y`, `定理 X.Y`, `命题 X.Y`, `推论 X.Y`, `式 (X.Y)` MUST match `evidence.json`'s `ref_catalog` (extracted from `.aux`/`.lof`/`.lot`/PDF and verified automatically by `run_static_audit`).
- **Exact Quantitative & Statistical Honesty**: Never conflate mean vs. median, never flip percentage-increase vs. percentage-reduction direction (e.g. if baseline is +46.8% higher than Ours, Ours reduces by 31.9%, NOT 46.8%!), never hide key equal-budget ablation baselines, always annotate every `†` caveat marker in footnotes, and always disclose evaluation budgets (e.g. communication rounds $B$ or seed counts).
- **Structural N-to-N & Teleprompter Discipline**: Headline counts MUST match bottom item counts (e.g. "四重难题" → 4 items); keep on-slide text to crisp keyword phrases (50–100 visible CJK chars) instead of 35-char academic written clauses; avoid monotonous identical slide templates across consecutive slides.
- **Zero Rendering Glitches**: Run `run_static_audit(check_com_overflow=True)` + `inspect-pptx` + visual `contact_sheet.png` inspection; confirm zero ISO-29500 XSD errors, zero bare LaTeX tokens (`mapsto`, `dagger`, raw `_`/`^`), zero overflow boxes, and zero tiny unreadable multi-panel crops.
- **University Template**: If a `.potx`/`.pptx` university master is provided, run `analyze_template_deck`, bind `meta.template_pptx`, and verify with `validate-pptx --original <template>`.
