# Genre Profile: Top-Tier Conference Oral / Spotlight (顶会学术报告)

## Audience & Stakes
- **Audience**: Large auditorium of tired researchers attending back-to-back talks; reading from 15–30 meters away.
- **Duration**: 5 min (Spotlight: 6–8 slides) or 12–15 min (Oral: 12–16 slides).
- **Core Objective**: Deliver **one unforgettable intuition** and make people want to read the paper / star the repo.

## Canonical Arc
1. **Hook (`main`)**: Start with a striking failure of existing methods or a sharp quantitative gap—zero boring historical preamble.
2. **Intuition Before Math (`main`)**: Explain the core insight visually (`diagram_spec` or `full_visual_evidence`) *before* showing a single equation.
3. **One Essential Equation (`main`, `formula_plus_intuition`)**: Show only the single defining objective/operator, with `highlight_terms` decoding the key novelty.
4. **Big-Picture Proof (`main`)**: 1 Pareto scatter or headline comparison chart (`chart_spec`) + 1 crisp ablation proving *why* it works.
5. **Take-Home & Call to Action (`closing`)**: 3 ultra-short takeaways + paper/code reference.

## Aesthetic & Pacing Rules
- **Ultra-Low Text Density**: Hard budget ≤ 260 chars/slide; never dense tables (>4 rows).
- **High Contrast**: `dark-keynote` or high-contrast `mit-crimson` / `klein-academic` for projector legibility.
- **Progressive Disclosure**: Prefer splitting a dense idea across 2 clean slides over cramming 1 slide.
