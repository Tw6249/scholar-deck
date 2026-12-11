# Genre Profile: Engineering Architecture & Codebase Review (技术架构 / RFC 评审)

## Audience & Stakes
- **Audience**: Principal engineers, tech leads, and cross-functional teammates.
- **Duration**: 15–30 minutes (10–18 slides).
- **Core Objective**: Align on system boundaries, code reality, trade-offs, latency/memory benchmarks, and rollout risk.

## Canonical Arc
1. **Context & Constraints (`main`)**: Problem statement, SLA/latency/security invariants, non-goals (explicitly cross-link `drop_list`).
2. **System Topology (`main`, `full_visual_evidence` / `code_plus_architecture`)**: Module DAG (`diagram_spec`) grounded directly in `code_anchors` and `module_edges`.
3. **Core Mechanism & Code Walkthrough (`main`, `code_plus_architecture`)**: Exact `file:Lstart-Lend` snippets highlighting critical state transitions or concurrency invariants.
4. **Design Trade-offs & Alternatives (`main`, `two_column_compare` / `table_plus_takeaways`)**: Option A vs Option B comparison matrix with highlighted decision.
5. **Benchmarks, Risks & Rollout Plan (`main`)**: Real benchmark plots + failure modes + phased verification milestones.

## Aesthetic & Pacing Rules
- **Precision Over Polish**: Every architecture box and benchmark number must trace to real repository files or logs (`evidence_refs`).
- **Code Legibility**: Show ≤ 18 focused lines per code block with `highlight_lines` marking the exact critical logic.
