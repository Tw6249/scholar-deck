# Genre Profile: Lab Group Meeting (课题组每周组会汇报)

## Audience & Stakes
- **Audience**: Advisor + lab peers who already know the broad domain.
- **Duration**: 10–20 minutes (10–16 main slides).
- **Core Objective**: **Truthful progress sync, debugging bottlenecks, failure analysis, and crisp decisions**—NOT a polished marketing pitch!

## Canonical Arc
1. **Compact Cover (`cover`)**: Topic, presenter, week/date, 1-line goal of this meeting.
2. **Delta Since Last Meeting (`main`, `metrics_grid` or `table_plus_takeaways`)**: What changed in code/experiments since last sync (directly anchor to `code:*` and metric tables).
3. **Implementation & Experimental Updates (`main`, `code_plus_architecture` / `visual_dominant_split`)**:
   - Concrete algorithmic changes with exact `file:line` code snippets (`code` block with `highlight_lines`).
   - Fresh quantitative curves or ablation deltas (`chart_spec` with `ablation_delta` or `line`).
4. **Failure Cases & Diagnostics (`main`, MANDATORY in lab meetings)**:
   - Show bad cases, loss spikes, OOM profiles, or hypotheses that *failed* and why. Advisors value honest failure diagnosis above all else.
5. **Open Questions & Next Week Plan (`main`)**: 2–3 concrete decision points for the advisor + actionable milestones for next week.

## Aesthetic & Pacing Rules
- **Density**: Slightly higher technical density is acceptable (compact tables + real code excerpts), but still keep assertions crisp and avoid paragraphs.
- **Visuals**: Prioritize real plots (`matplotlib`), code diffs/snippets, and annotated qualitative outputs over fancy cover art.
