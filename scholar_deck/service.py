"""High-level ScholarDeck orchestration service shared cleanly by MCP Server and Phynoma FastAPI routes."""
from __future__ import annotations

from pathlib import Path
from typing import Any, Sequence

from .bridges import WindowsPowerPointBridge
from .compilers import (
    AcademicPosterCompiler,
    BriefHandoutCompiler,
    PptxNativeCompiler,
    PresenterGuideCompiler,
    SlidevCompiler,
    TypstTouyingCompiler,
)
from .ingestors import CodeRepoIngestor, LatexIngestor, MarkdownIngestor, PdfIngestor, ingest_sources
from .models import AuditReport, BuildArtifact, PresentationIR, PresentationUnit, ThemePack
from .ports import ExtensionRegistry
from .qa import AcademicDesignCritic, render_deck_snapshots
from .themes import BUILTIN_THEMES, extract_template_schema, load_user_theme_packs
from .visuals import FigureAnnotator, MathFormulaGenerator, MatplotlibChartGenerator, VectorDiagramGenerator
from .workspace import DeckWorkspace, list_workspace_decks, sanitize_deck_id


def build_default_registry() -> ExtensionRegistry:
    reg = ExtensionRegistry()
    # Port 1: Ingestors
    reg.register_ingestor(LatexIngestor())
    reg.register_ingestor(PdfIngestor())
    reg.register_ingestor(MarkdownIngestor())
    reg.register_ingestor(CodeRepoIngestor())
    # Port 2: Visual Generators
    reg.register_visual(MatplotlibChartGenerator())
    reg.register_visual(VectorDiagramGenerator())
    reg.register_visual(MathFormulaGenerator())
    reg.register_visual(FigureAnnotator())
    # Port 3: Dual-Engine + Companion Guide + Beyond-PPT Target Compilers
    reg.register_compiler(PptxNativeCompiler())
    reg.register_compiler(TypstTouyingCompiler())
    reg.register_compiler(PresenterGuideCompiler())
    reg.register_compiler(AcademicPosterCompiler())
    reg.register_compiler(BriefHandoutCompiler())
    reg.register_compiler(SlidevCompiler())
    # Port 5: Theme Registry (built-ins + ~/.scholar-deck/packs/*)
    for pack in BUILTIN_THEMES.values():
        reg.register_theme(pack)
    for pack in load_user_theme_packs().values():
        reg.register_theme(pack)
    # Port 6: Windows COM / Cross-platform Host Bridge
    bridge = WindowsPowerPointBridge()
    reg.register_bridge(bridge)
    # Port 4: Visual & Academic Design Critic
    reg.register_critic(AcademicDesignCritic(bridge=bridge))
    return reg


class ScholarDeckService:
    """Single clean service façade powering the 10 MCP tools and Phynoma's Workbench API."""

    def __init__(self, registry: ExtensionRegistry | None = None) -> None:
        self.registry = registry or build_default_registry()
        self.bridge = WindowsPowerPointBridge()

    def _ws(self, workspace_root: str | Path, deck_id: str) -> DeckWorkspace:
        return DeckWorkspace(Path(workspace_root), deck_id)

    def capabilities(self) -> dict[str, Any]:
        from .compilers.typst_runtime import typst_available, typst_backend

        snap = self.registry.snapshot_capabilities()
        snap["typst_available"] = typst_available()
        snap["typst_backend"] = typst_backend()
        return snap

    def list_themes(self) -> list[dict[str, Any]]:
        return [t.model_dump() for t in self.registry.list_themes()]

    def list_decks(self, workspace_root: str | Path) -> list[dict[str, Any]]:
        return [d.model_dump() for d in list_workspace_decks(Path(workspace_root))]

    def get_deck_detail(self, workspace_root: str | Path, deck_id: str) -> dict[str, Any]:
        dw = self._ws(workspace_root, deck_id)
        ir = dw.load_ir()
        ev = dw.load_evidence()
        audit = dw.load_audit()
        state = dw.load_state()
        return {
            "summary": dw.summary().model_dump(),
            "ir": ir.model_dump() if ir else None,
            "evidence": ev.model_dump() if ev else None,
            "audit": audit.model_dump() if audit else None,
            "contact_sheets": state.get("contact_sheets") or {},
        }

    # ---------- Tool 1: ingest_project_sources ----------
    def ingest_project_sources(
        self,
        workspace_root: str | Path,
        source_paths: Sequence[str | Path],
        *,
        deck_id: str = "",
        title: str = "",
    ) -> dict[str, Any]:
        resolved_sources: list[Path] = []
        ws_root = Path(workspace_root).expanduser().resolve()
        for s in source_paths:
            p = Path(s)
            if not p.is_absolute():
                p = (ws_root / p).resolve()
            if p.exists():
                resolved_sources.append(p)
        if not resolved_sources:
            raise FileNotFoundError(f"No valid source files/directories found in: {list(source_paths)}")

        final_deck_id = sanitize_deck_id(deck_id or resolved_sources[0].stem)
        dw = self._ws(ws_root, final_deck_id)
        graph = ingest_sources(
            final_deck_id,
            resolved_sources,
            dw.assets_dir,
            self.registry.ingestors(),
            title=title,
        )
        ev_file = dw.save_evidence(graph)
        return {
            "deck_id": final_deck_id,
            "evidence_path": str(ev_file),
            "title": graph.title,
            "authors": graph.authors,
            "abstract": graph.abstract[:600],
            "counts": {
                "sections_and_items": len(graph.items),
                "figures": len(graph.figures),
                "tables": len(graph.tables),
                "formulas": len(graph.formulas),
                "code_anchors": len(graph.code_anchors),
                "module_edges": len(graph.module_edges),
                "citations": len(graph.citations),
                "ref_catalog": len(graph.ref_catalog),
            },
            "ref_catalog_by_kind": {
                kind: sorted(
                    {rec["number"] for rec in graph.ref_catalog.values() if rec.get("kind") == kind},
                    key=lambda s: [int(x) if x.isdigit() else 0 for x in s.split(".")],
                )
                for kind in sorted({rec.get("kind", "") for rec in graph.ref_catalog.values() if rec.get("kind")})
            },
            "sections": [
                {"evidence_id": i.evidence_id, "title": i.title, "locator": i.source_locator, "summary": i.summary[:220], "numbers": i.numbers[:8]}
                for i in graph.items[:24]
            ],
            "figures": [
                {"evidence_id": f.evidence_id, "label": f.label, "caption": f.caption[:180], "path": f.path, "aspect_ratio": f.aspect_ratio}
                for f in graph.figures[:18]
            ],
            "tables": [
                {"evidence_id": t.evidence_id, "label": t.label, "caption": t.caption[:160], "headers": t.headers, "row_count": len(t.rows)}
                for t in graph.tables[:12]
            ],
            "formulas": [
                {"evidence_id": f.evidence_id, "label": f.label, "latex": f.latex[:180]}
                for f in graph.formulas[:12]
            ],
            "code_anchors": [
                {"evidence_id": c.evidence_id, "file": c.file_path, "symbol": c.symbol, "lines": f"L{c.start_line}-L{c.end_line}"}
                for c in graph.code_anchors[:20]
            ],
        }

    # ---------- Tool 2: analyze_template_deck ----------
    def analyze_template_deck(self, template_path: str | Path) -> dict[str, Any]:
        schema = extract_template_schema(Path(template_path))
        return schema.model_dump()

    # ---------- Tool 3: validate_and_preview_ir ----------
    def validate_and_preview_ir(
        self,
        workspace_root: str | Path,
        ir_payload: dict[str, Any],
    ) -> dict[str, Any]:
        ir = PresentationIR.model_validate(ir_payload)
        dw = self._ws(workspace_root, ir.deck_id)
        ir_file = dw.save_ir(ir)
        ev = dw.load_evidence()
        theme = self.registry.theme(ir.meta.theme_id)
        critic = AcademicDesignCritic(bridge=self.bridge, check_com_overflow=False)
        audit = critic.evaluate(ir, ev, None, theme=theme)
        dw.save_audit(audit)
        return {
            "ok": audit.passed,
            "deck_id": ir.deck_id,
            "ir_path": str(ir_file),
            "meta": ir.meta.model_dump(),
            "narrative_arc": ir.narrative_arc.model_dump(),
            "units_preview": [
                {
                    "index": idx,
                    "id": u.id,
                    "section_id": u.section_id,
                    "role": u.role,
                    "page_job": u.page_job,
                    "assertion": u.assertion,
                    "layout_intent": u.layout_intent,
                    "block_types": [b.type for b in u.blocks],
                    "evidence_refs": u.evidence_refs,
                    "estimated_seconds": u.estimated_seconds,
                    "speaker_notes": u.speaker_notes[:220],
                }
                for idx, u in enumerate(ir.units, start=1)
            ],
            "audit": audit.model_dump(),
        }

    # ---------- Tool 4: generate_data_chart ----------
    def generate_data_chart(
        self,
        workspace_root: str | Path,
        deck_id: str,
        spec: dict[str, Any],
        *,
        theme_id: str = "klein-academic",
    ) -> dict[str, Any]:
        dw = self._ws(workspace_root, deck_id)
        theme = self.registry.theme(theme_id)
        asset = self.registry.visual("matplotlib").render(spec, theme.tokens, dw.assets_dir / "generated")
        return asset.model_dump()

    # ---------- Tool 5: generate_vector_diagram ----------
    def generate_vector_diagram(
        self,
        workspace_root: str | Path,
        deck_id: str,
        spec: dict[str, Any],
        *,
        theme_id: str = "klein-academic",
    ) -> dict[str, Any]:
        dw = self._ws(workspace_root, deck_id)
        theme = self.registry.theme(theme_id)
        asset = self.registry.visual("diagram").render(spec, theme.tokens, dw.assets_dir / "generated")
        return asset.model_dump()

    # ---------- Tool 6: annotate_source_figure ----------
    def annotate_source_figure(
        self,
        workspace_root: str | Path,
        deck_id: str,
        spec: dict[str, Any],
        *,
        theme_id: str = "klein-academic",
    ) -> dict[str, Any]:
        dw = self._ws(workspace_root, deck_id)
        theme = self.registry.theme(theme_id)
        asset = self.registry.visual("annotator").render(spec, theme.tokens, dw.assets_dir / "generated")
        return asset.model_dump()

    # ---------- Tool 7: compile_presentation (Dual-Engine + Auto Companion Guide .md & .pdf!) ----------
    def compile_presentation(
        self,
        workspace_root: str | Path,
        deck_id: str,
        targets: Sequence[str] = ("pptx", "typst", "guide"),
        *,
        apply_morph: bool = False,
        render_snapshots: bool = True,
        include_guide: bool = True,
    ) -> dict[str, Any]:
        dw = self._ws(workspace_root, deck_id)
        ir = dw.load_ir()
        if ir is None:
            raise FileNotFoundError(f"PresentationIR not found for deck '{deck_id}'. Run validate_and_preview_ir first.")
        theme: ThemePack = self.registry.theme(ir.meta.theme_id)

        # Invariant: EVERY PPT/Slide compilation automatically accompanies a zero-prerequisite Presenter Guide (.md + .pdf)!
        effective_targets = list(targets)
        if include_guide and any(t in {"pptx", "typst"} for t in effective_targets) and "guide" not in effective_targets:
            effective_targets.append("guide")

        artifacts: list[dict[str, Any]] = []
        snapshots: dict[str, Any] = {}
        # Slide engines see slide_caption in place of caption; the guide keeps the full captions.
        slide_ir = ir.model_copy(deep=True)
        for u in slide_ir.units:
            for b in u.blocks:
                if b.slide_caption is not None:
                    b.caption = b.slide_caption
        for tgt in effective_targets:
            compiler = self.registry.compiler(tgt)
            art: BuildArtifact = compiler.compile(ir if tgt == "guide" else slide_ir, theme, dw.assets_dir, dw.build_dir)
            if tgt == "pptx" and apply_morph:
                morph_res = self.bridge.apply_morph_transitions(Path(art.output_path))
                art.metadata["morph"] = morph_res
            dw.record_artifact(tgt, art.output_path)
            if tgt == "guide" and art.source_path:
                dw.record_artifact("guide_md", art.source_path)
            artifacts.append(art.model_dump())

            if render_snapshots and tgt in {"pptx", "typst", "poster"}:
                snap = render_deck_snapshots(
                    Path(art.output_path),
                    dw.snapshots_dir / tgt,
                    bridge=self.bridge,
                )
                if snap.get("ok"):
                    dw.record_snapshots(tgt, snap["slides"], snap.get("contact_sheet"))
                snapshots[tgt] = snap

        return {
            "ok": True,
            "deck_id": ir.deck_id,
            "theme_id": theme.id,
            "artifacts": artifacts,
            "snapshots": snapshots,
        }

    # ---------- Tool 8: run_static_audit ----------
    def run_static_audit(
        self,
        workspace_root: str | Path,
        deck_id: str,
        *,
        check_com_overflow: bool = True,
    ) -> dict[str, Any]:
        dw = self._ws(workspace_root, deck_id)
        ir = dw.load_ir()
        if ir is None:
            raise FileNotFoundError(f"PresentationIR not found for deck '{deck_id}'.")
        ev = dw.load_evidence()
        theme = self.registry.theme(ir.meta.theme_id)
        state = dw.load_state()
        recorded_pptx = (state.get("artifacts") or {}).get("pptx")
        pptx_path = Path(recorded_pptx) if recorded_pptx and Path(recorded_pptx).is_file() else (dw.build_dir / f"{ir.deck_id}.pptx")
        critic = AcademicDesignCritic(bridge=self.bridge, check_com_overflow=check_com_overflow)
        report: AuditReport = critic.evaluate(ir, ev, pptx_path if pptx_path.is_file() else None, theme=theme)
        dw.save_audit(report)
        return report.model_dump()

    # ---------- Tool 9: render_visual_snapshots ----------
    def render_visual_snapshots(
        self,
        workspace_root: str | Path,
        deck_id: str,
        target: str = "pptx",
        *,
        dpi: int = 160,
    ) -> dict[str, Any]:
        dw = self._ws(workspace_root, deck_id)
        state = dw.load_state()
        art_path = (state.get("artifacts") or {}).get(target)
        if not art_path:
            default_map = {
                "pptx": dw.build_dir / f"{deck_id}.pptx",
                "typst": dw.build_dir / f"{deck_id}.pdf",
                "guide": dw.build_dir / f"{deck_id}_guide.pdf",
                "poster": dw.build_dir / f"{deck_id}_poster.pdf",
                "brief": dw.build_dir / f"{deck_id}_brief.pdf",
            }
            art_path = str(default_map.get(target, dw.build_dir / f"{deck_id}.pptx"))
        snap = render_deck_snapshots(Path(art_path), dw.snapshots_dir / target, bridge=self.bridge, dpi=dpi)
        if snap.get("ok"):
            dw.record_snapshots(target, snap["slides"], snap.get("contact_sheet"))
        return snap

    # ---------- Tool 10: patch_slide_and_sync ----------
    def patch_slide_and_sync(
        self,
        workspace_root: str | Path,
        deck_id: str,
        unit_id: str,
        patch: dict[str, Any],
        *,
        recompile_targets: Sequence[str] = ("pptx", "typst", "guide"),
        open_in_powerpoint: bool = False,
    ) -> dict[str, Any]:
        dw = self._ws(workspace_root, deck_id)
        ir = dw.load_ir()
        if ir is None:
            raise FileNotFoundError(f"PresentationIR not found for deck '{deck_id}'.")

        found = False
        for idx, u in enumerate(ir.units):
            if u.id == unit_id:
                merged = u.model_dump()
                merged.update(patch)
                ir.units[idx] = PresentationUnit.model_validate(merged)
                found = True
                break
        if not found:
            raise KeyError(f"Unit '{unit_id}' not found in deck '{deck_id}'.")

        dw.save_ir(ir)
        compile_res = self.compile_presentation(workspace_root, deck_id, targets=recompile_targets, render_snapshots=True)
        audit_res = self.run_static_audit(workspace_root, deck_id, check_com_overflow=False)
        open_res = None
        if open_in_powerpoint:
            pptx_art = next((a["output_path"] for a in compile_res["artifacts"] if a["target"] == "pptx"), None)
            if pptx_art:
                open_res = self.bridge.open_in_desktop_app(Path(pptx_art))
        return {
            "ok": True,
            "patched_unit_id": unit_id,
            "compile": compile_res,
            "audit": audit_res,
            "desktop_open": open_res,
        }
