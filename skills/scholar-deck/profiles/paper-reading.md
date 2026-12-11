# Genre Profile: Literature Reading Seminar (经典/前沿学术论文精读研讨)

## Audience & Stakes
- **Audience**: Research advisor and lab peers (some know adjacent fields, some have never read this specific paper).
- **Duration**: 15–25 minutes (12–18 main slides + 1–3 proof/derivation backup slides).
- **Core Objective**: Help everyone in the room **rapidly grasp the paper's exact problem, core mathematical/algorithmic idea, empirical proof, AND hidden assumptions / failure boundaries** — NOT an uncritical promotional summary.

## Canonical Arc (Story-First Scholarly Seminar)
1. **Cover (`cover`)**: Paper title, original English title, exact authors/affiliation/venue (`Journal/Conf Year`), and `central_question`.
2. **Concrete Physical / Scientific Dilemma (`main`, `visual_top_columns_bottom`)**: BEFORE any citation table or ODEs, open with ONE intuitive diagram showing *why* naive solutions break and posing the exact research question.
3. **Exact Position in Literature (`main`, `table_plus_takeaways`)**: Clean Booktabs comparison table citing exact baseline papers (`footnote_citations` MANDATORY) — highlight the structural trade-off the paper resolves.
4. **System Blueprint (`main`, `visual_top_columns_bottom`)**: One unified mechanism diagram mapping the paper's components so listeners never get lost in equations.
5. **Core Theory & Formal Results (`theorem` + `formula_plus_intuition`)**:
   - Use native `theorem` blocks (`Theorem`, `Lemma`, `Proposition`, `Assumption`, `Remark`) for rigorous statements + brief proof intuition (`proof_sketch`).
   - Use native `algorithm` blocks (`algorithm2e` style) or exact minimal code excerpts to make the procedure reproducible.
6. **Empirical / Numerical Verification (`full_visual_evidence` / `visual_top_columns_bottom`)**: Reproduced or source figures with exact parameter regimes, error bounds, and regime caveats.
7. **Synthesis, Hidden Assumptions & Critical Appraisal (`two_column_compare`)**:
   - Left: Direct answers back to the opening `central_question`.
   - Right: Explicit **hidden assumptions, failure modes, computational/communication limits, and open problems** for our own lab.
8. **Proof & Derivation Backup (`role="backup"`)**: Detailed stability proofs, ablation tables, or extended bounds ready for tough Q&A.

## Anti-Commercial Discipline
- Never use promotional slogans or commercial KPI dashboard spam; every numerical claim must specify its exact experimental regime or theoretical bound.
- Always ship with the automatic zero-prerequisite Presenter's Guide (`_guide.md` + `_guide.pdf`) so any lab member can present the paper fluently.
