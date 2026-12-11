# ScholarDeck (`v0.4.1`)

**ScholarDeck** is an evidence-grounded, dual-engine academic and technical presentation plugin (**Skill + MCP Server + CLI + Windows PowerPoint COM Bridge**) that transforms **papers (LaTeX / `.aux` / PDF)** and **codebases** into publication-grade slide decks.

From a single medium-agnostic `PresentationIR`, ScholarDeck compiles simultaneously to:
- **Native Editable PowerPoint (`.pptx`)** with native OMML math equations, PowerPoint Sections (`p14:sectionLst`), Fade animations, embedded MP4 videos (OOXML autoplay + seamless loop + click-to-toggle-pause), and ISO/IEC 29500 OOXML validation.
- **Typeset `Typst Touying` PDF (`.pdf`)** with native Typst math, crisp HD video poster frames, proportional booktabs tables, and zero raw LaTeX leakage.
- **Companion Presenter's Guide (`.md` + `.pdf`)** with slide-by-slide oral scripts, delivery tips, prerequisite glossary, and anticipated Q&A.
- **Beyond-PPT Targets**: A0 Academic Poster (`.pdf`), 1-Page Brief / Q&A Handout (`.pdf` + `.md`), and Slidev (`slides.md`).

---

## Key Capabilities

1. **Evidence-Grounded Ingestion (`ingest_project_sources`)**:
   - Parses LaTeX (`.tex`, `.aux`, `.lof`, `.lot`, `.bib`), PyMuPDF PDFs (caption-guided figure crops & tables), Markdown, and Codebase AST + CSV/JSON metrics into a unified `EvidenceGraph` with ground-truth figure/table/equation numbering verification.
2. **Assertion-Evidence Architecture & Academic Layouts**:
   - Enforces Assertion-Evidence headlines, explicit `drop_list` (omissions & backup deferrals), time budgeting, and specialized academic layouts (`figure_left_bullets_right`, `top_banner_split`, `theorem_left_visual_right`, `dual_visuals_plus_note`, `timeline_plus_5grid`, `table_plus_2x2`, `grid_2x2`, `table_top_summary_bottom`, etc.).
   - Includes institutional & academic themes (including `cug-defense-blue` pure-white university defense chrome with section progress bar).
3. **Native Embedded Video & Scientific Visual Pipeline**:
   - Publication-grade Matplotlib charts, layered vector/TikZ diagrams, native PowerPoint OMML equations + Typst math, non-destructive figure annotations, and full OOXML video timing (`autoplay` + `loop` + click-to-pause/resume) with HD poster fallbacks for PDF export.
4. **Defense-Grade Quality Assurance (`run_static_audit`, `validate-pptx`)**:
   - ISO/IEC 29500 OOXML structural & XSD validation + lossless XML slide surgery (`ooxml_validator.py`, `pptx_surgery.py`).
   - Design linter (font floors, title-position consistency, contrast ratio, table hygiene, section alignment).
   - **Windows PowerPoint COM Bridge**: real Microsoft PowerPoint PDF/PNG visual snapshot rendering and true `TextFrame2` bounding-box overflow detection (`com_overflow_count == 0`).
5. **Cross-Agent Portability (MCP + Skill + 100% Parity CLI)**:
   - Works natively with **Google Antigravity**, **Claude Code**, **OpenAI Codex**, **Cursor**, **Gemini CLI**, **OpenCode**, **Windsurf**, and **VS Code**.

---

## Installation

### Prerequisites
- **Python 3.11+**
- Optional (recommended):
  - **Windows + Microsoft PowerPoint** for true PowerPoint COM overflow inspection and slide snapshot rendering (`pip install -e ".[windows]"`).
  - **Pandoc** for LaTeX → native PowerPoint OMML equations.
  - **Typst** (bundled via `typst` Python wheel on x86_64/arm64) for `Typst Touying` PDF compilation.

### Install from GitHub

```bash
git clone https://github.com/Tw6249/scholar-deck.git
cd scholar-deck

# Standard install
pip install -e .

# Windows users (includes pywin32 for Microsoft PowerPoint COM bridge)
pip install -e ".[windows]"
```

### Register MCP + `SKILL.md` into Local AI Agents

```bash
# 1. Verify Python, Typst, Pandoc, PowerPoint COM, and detected agents
scholar-deck doctor

# 2. List supported agent targets & installation status
scholar-deck targets

# 3. Auto-detect installed agents and install MCP + SKILL.md
scholar-deck install --target auto

# Lightweight CLI-only mode (installs SKILL.md + CLI runtime without MCP config)
scholar-deck install --target auto --mode cli

# Or target specific agent(s)
scholar-deck install --target antigravity,claude,codex,cursor,gemini,opencode

# Uninstall cleanly
scholar-deck uninstall --target claude,codex
```

---

## Unified CLI (100% Parity with MCP Tools)

Every MCP tool is mirrored as a UTF-8 JSON CLI command powered by the same `ScholarDeckService`:

```bash
scholar-deck ingest -w . --deck-id demo paper.pdf
scholar-deck validate-ir -w . --ir-file ir.json
scholar-deck chart -w . --deck-id demo --spec-file chart.json
scholar-deck diagram -w . --deck-id demo --spec-file diagram.json
scholar-deck compile -w . --deck-id demo --targets pptx,typst,guide
scholar-deck audit -w . --deck-id demo
scholar-deck validate-pptx output.pptx
scholar-deck snapshots -w . --deck-id demo --target pptx
scholar-deck patch -w . --deck-id demo --unit-id u-01 --patch-file patch.json

# Or invoke any canonical MCP tool directly via JSON arguments
scholar-deck call compile_presentation -w . --args-json '{"deck_id": "demo", "targets": ["pptx", "typst", "guide"]}'
```

---

## Supported Agent Targets

| Target ID | Agent | MCP Config Path | Skill Directory |
| --- | --- | --- | --- |
| `antigravity` | Google Antigravity | `~/.gemini/config/plugins/scholar-deck/mcp_config.json` | `~/.gemini/config/plugins/scholar-deck/skills/scholar-deck/` |
| `claude` | Claude Code | `~/.claude.json` (`mcpServers`) | `~/.claude/skills/scholar-deck/` |
| `codex` | OpenAI Codex | `~/.codex/config.toml` (`[mcp_servers."scholar-deck"]`) | `~/.codex/skills/scholar-deck/` & `~/.agents/skills/scholar-deck/` |
| `cursor` | Cursor | `~/.cursor/mcp.json` (`mcpServers`) | `~/.cursor/skills/scholar-deck/` |
| `gemini` | Gemini CLI | `~/.gemini/settings.json` (`mcpServers`) | `~/.gemini/skills/scholar-deck/` |
| `opencode` | OpenCode | `~/.config/opencode/opencode.json` (`mcp`) | `~/.config/opencode/skills/scholar-deck/` |
| `windsurf` | Windsurf | `~/.codeium/windsurf/mcp_config.json` (`mcpServers`) | — |
| `vscode` | VS Code (Copilot MCP) | `<AppData>/Code/User/mcp.json` (`servers`) | — |
| `agents` | Standard Agents Dir | `~/.agents/mcp.json` (`mcpServers`) | `~/.agents/skills/scholar-deck/` |

---

## Repository Layout

```text
scholar-deck/
├── .claude-plugin/plugin.json   # Claude Code plugin manifest
├── .mcp.json                    # Portable MCP server definition
├── mcp_config.json              # Antigravity / standard MCP config
├── plugin.json                  # Plugin metadata
├── pyproject.toml               # Python package & CLI entrypoints
├── setup.py                     # Wheel asset bundle hook
├── assets/logo.svg              # Plugin icon
├── skills/scholar-deck/         # SKILL.md + 5 academic presentation profiles
└── scholar_deck/
    ├── compilers/               # Dual-engine PPTX (native OOXML), Typst Touying, Guide, Poster/Brief/Slidev
    ├── ingestors/               # LaTeX (.tex/.aux/.bib), PDF (PyMuPDF), Markdown, Codebase AST
    ├── visuals/                 # Charts, vector diagrams, OMML math, figure preparation & annotation
    ├── qa/                      # ISO-29500 OOXML validator, XML surgery, design linter, visual renderer
    ├── bridges/                 # Windows Microsoft PowerPoint COM bridge
    ├── ui/                      # Interactive MCP App HTML preview
    ├── agent_installer.py       # Multi-agent auto-installer
    ├── mcp_server.py            # MCP server (10 tools)
    └── cli.py                   # Unified CLI
```

## License

MIT License — see [LICENSE](LICENSE).
