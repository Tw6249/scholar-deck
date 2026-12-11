"""Official ScholarDeck MCP Server exposing 10 high-cohesion semantic tools + SEP-1865 MCP App preview UI."""
from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any

from .agent_installer import resolve_plugin_assets_root
from .service import ScholarDeckService

try:
    from mcp.server.mcpserver import MCPServer as _BaseMCP  # mcp >= 2.0
except ImportError:
    from mcp.server.fastmcp import FastMCP as _BaseMCP  # type: ignore[no-redef]

PREVIEW_APP_URI = "ui://scholar-deck/preview.html"
PREVIEW_INLINE_META = {"ui": {"resourceUri": PREVIEW_APP_URI}}
PREVIEW_PANE_META = {
    "ui": {"resourceUri": PREVIEW_APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {"type": "aux_pane", "title": "ScholarDeck Preview"},
        ]
    },
}


def _default_workspace(workspace_root: str) -> str:
    if workspace_root and workspace_root.strip():
        return workspace_root.strip()
    return os.environ.get("SCHOLAR_DECK_WORKSPACE") or os.getcwd()


def create_mcp_server(service: ScholarDeckService | None = None) -> Any:
    svc = service or ScholarDeckService()
    mcp = _BaseMCP(
        name="scholar-deck",
        instructions=(
            "ScholarDeck builds evidence-grounded academic & technical presentations from papers and codebases, "
            "delivering dual-engine native PPTX + Typst Touying PDF together with an automatic zero-prerequisite Presenter's Guide (.md + .pdf) "
            "(plus optional A0 Poster, 1-Page Brief, and Slidev) with Windows PowerPoint COM visual QA. "
            "Always ingest sources -> validate PresentationIR -> compile -> audit -> inspect snapshots."
        ),
    )

    @mcp.resource(
        PREVIEW_APP_URI,
        name="ScholarDeck Interactive Preview",
        mime_type="text/html;profile=mcp-app",
        meta={"ui": {"prefersBorder": False}},
    )
    def preview_app_html() -> str:
        html_path = Path(__file__).parent / "ui" / "preview_app.html"
        return html_path.read_text(encoding="utf-8")

    @mcp.resource(
        "scholar-deck://skill/SKILL.md",
        name="ScholarDeck Protocol (SKILL.md)",
        mime_type="text/markdown",
    )
    def skill_protocol_md() -> str:
        skill_file = resolve_plugin_assets_root() / "skills" / "scholar-deck" / "SKILL.md"
        return skill_file.read_text(encoding="utf-8") if skill_file.is_file() else ""

    @mcp.resource(
        "scholar-deck://skill/profiles/{profile_name}",
        name="ScholarDeck Genre Profile",
        mime_type="text/markdown",
    )
    def skill_profile_md(profile_name: str) -> str:
        safe = Path(profile_name).name
        if not safe.endswith(".md"):
            safe = f"{safe}.md"
        prof_file = resolve_plugin_assets_root() / "skills" / "scholar-deck" / "profiles" / safe
        if not prof_file.is_file():
            raise FileNotFoundError(f"Unknown ScholarDeck profile: {safe}")
        return prof_file.read_text(encoding="utf-8")

    # Tool 1
    @mcp.tool(
        name="ingest_project_sources",
        description="Ingest academic papers (LaTeX/PDF/Markdown) and codebases (Python AST, TS/JS, YAML/CSV/JSON metrics) into an EvidenceGraph with unique evidence_id anchors and lossless extracted figures.",
    )
    def ingest_project_sources(
        source_paths: list[str],
        workspace_root: str = "",
        deck_id: str = "",
        title: str = "",
    ) -> dict[str, Any]:
        return svc.ingest_project_sources(
            _default_workspace(workspace_root),
            source_paths,
            deck_id=deck_id,
            title=title,
        )

    # Tool 2
    @mcp.tool(
        name="analyze_template_deck",
        description="Analyze an existing university/lab .pptx or .potx template deck to extract its ThemeTokens, slide dimensions, and layout placeholder schema.",
    )
    def analyze_template_deck(template_path: str) -> dict[str, Any]:
        return svc.analyze_template_deck(template_path)

    # Tool 3 (attached to MCP App interactive preview!)
    @mcp.tool(
        name="validate_and_preview_ir",
        description="Validate and save a medium-agnostic PresentationIR (Assertion-Evidence units, narrative arc, explicit drop_list, evidence bindings, duration budget) and open the interactive preview.",
        meta=PREVIEW_PANE_META,
    )
    def validate_and_preview_ir(
        ir_json: str | dict[str, Any],
        workspace_root: str = "",
    ) -> dict[str, Any]:
        payload = json.loads(ir_json) if isinstance(ir_json, str) else ir_json
        return svc.validate_and_preview_ir(_default_workspace(workspace_root), payload)

    # Tool 4
    @mcp.tool(
        name="generate_data_chart",
        description="Render a publication-grade Matplotlib scientific chart (bar, grouped_bar, horizontal_bar, line, scatter_pareto, heatmap, ablation_delta) styled with the deck's ThemeTokens.",
    )
    def generate_data_chart(
        deck_id: str,
        spec_json: str | dict[str, Any],
        workspace_root: str = "",
        theme_id: str = "klein-academic",
    ) -> dict[str, Any]:
        spec = json.loads(spec_json) if isinstance(spec_json, str) else spec_json
        return svc.generate_data_chart(_default_workspace(workspace_root), deck_id, spec, theme_id=theme_id)

    # Tool 5
    @mcp.tool(
        name="generate_vector_diagram",
        description="Synthesize a clean layered architecture/pipeline/DAG vector diagram (SVG + high-DPI PNG) styled with the deck's ThemeTokens for VLM visual inspection and embedding.",
    )
    def generate_vector_diagram(
        deck_id: str,
        spec_json: str | dict[str, Any],
        workspace_root: str = "",
        theme_id: str = "klein-academic",
    ) -> dict[str, Any]:
        spec = json.loads(spec_json) if isinstance(spec_json, str) else spec_json
        return svc.generate_vector_diagram(_default_workspace(workspace_root), deck_id, spec, theme_id=theme_id)

    # Tool 6
    @mcp.tool(
        name="annotate_source_figure",
        description="Losslessly crop a region from a source PDF or paper figure and overlay clean vector highlight boxes or directional callout arrows.",
    )
    def annotate_source_figure(
        deck_id: str,
        spec_json: str | dict[str, Any],
        workspace_root: str = "",
        theme_id: str = "klein-academic",
    ) -> dict[str, Any]:
        spec = json.loads(spec_json) if isinstance(spec_json, str) else spec_json
        return svc.annotate_source_figure(_default_workspace(workspace_root), deck_id, spec, theme_id=theme_id)

    # Tool 7
    @mcp.tool(
        name="compile_presentation",
        description="Compile PresentationIR into dual-engine native editable PPTX + Typst Touying PDF AND an automatic companion Presenter's Guide (.md + editorial A4 .pdf with storyline, glossary, spoken scripts, deep knowledge notes, and Q&A playbook).",
    )
    def compile_presentation(
        deck_id: str,
        targets: list[str] | None = None,
        workspace_root: str = "",
        apply_morph: bool = False,
        render_snapshots: bool = True,
    ) -> dict[str, Any]:
        return svc.compile_presentation(
            _default_workspace(workspace_root),
            deck_id,
            targets=targets or ["pptx", "typst", "guide"],
            apply_morph=apply_morph,
            render_snapshots=render_snapshots,
        )

    # Tool 8
    @mcp.tool(
        name="run_static_audit",
        description="Run OOXML structural validation, WCAG AA contrast check, Assertion-Evidence academic linter, evidence grounding check, and Windows PowerPoint COM real text-overflow inspection.",
    )
    def run_static_audit(
        deck_id: str,
        workspace_root: str = "",
        check_com_overflow: bool = True,
    ) -> dict[str, Any]:
        return svc.run_static_audit(_default_workspace(workspace_root), deck_id, check_com_overflow=check_com_overflow)

    # Tool 9
    @mcp.tool(
        name="render_visual_snapshots",
        description="Render per-slide high-DPI PNGs and a numbered 3-column Contact Sheet for VLM aesthetic & alignment inspection (uses Windows PowerPoint COM for PPTX, PyMuPDF for Typst PDF).",
    )
    def render_visual_snapshots(
        deck_id: str,
        target: str = "pptx",
        workspace_root: str = "",
        dpi: int = 160,
    ) -> dict[str, Any]:
        return svc.render_visual_snapshots(_default_workspace(workspace_root), deck_id, target=target, dpi=dpi)

    # Tool 10
    @mcp.tool(
        name="patch_slide_and_sync",
        description="Patch a single PresentationUnit by unit_id, recompile selected targets, re-audit, and optionally open the updated PPTX directly in Microsoft PowerPoint on Windows.",
    )
    def patch_slide_and_sync(
        deck_id: str,
        unit_id: str,
        patch_json: str | dict[str, Any],
        workspace_root: str = "",
        recompile_targets: list[str] | None = None,
        open_in_powerpoint: bool = False,
    ) -> dict[str, Any]:
        patch = json.loads(patch_json) if isinstance(patch_json, str) else patch_json
        return svc.patch_slide_and_sync(
            _default_workspace(workspace_root),
            deck_id,
            unit_id,
            patch,
            recompile_targets=recompile_targets or ["pptx", "typst", "guide"],
            open_in_powerpoint=open_in_powerpoint,
        )

    return mcp


def main() -> None:
    server = create_mcp_server()
    server.run(transport="stdio")


if __name__ == "__main__":
    main()
