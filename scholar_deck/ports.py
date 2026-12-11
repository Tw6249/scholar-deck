"""Six upgradeable hexagonal extension ports (Protocols) + dynamic ExtensionRegistry."""
from __future__ import annotations

from pathlib import Path
from typing import Any, Protocol, runtime_checkable

from .models import (
    AuditReport,
    BuildArtifact,
    EvidenceGraph,
    PresentationIR,
    ThemePack,
    ThemeTokens,
    VisualAsset,
)


@runtime_checkable
class SourceIngestor(Protocol):
    """Port 1: Ingests external materials (LaTeX, PDF, Code, Jupyter, W&B, Git) into EvidenceGraph."""

    id: str

    def supports(self, path: Path) -> bool: ...

    def ingest(self, path: Path, assets_dir: Path, graph: EvidenceGraph) -> None: ...


@runtime_checkable
class VisualGenerator(Protocol):
    """Port 2: Synthesizes publication-grade charts, diagrams, formulas, or annotated source figures."""

    engine_id: str
    capabilities: set[str]

    def render(self, spec: dict[str, Any], theme: ThemeTokens, out_dir: Path) -> VisualAsset: ...


@runtime_checkable
class TargetCompiler(Protocol):
    """Port 3: Compiles medium-agnostic PresentationIR into concrete deliverable formats."""

    target_id: str
    ir_min_version: str

    def compile(
        self,
        ir: PresentationIR,
        theme: ThemePack,
        assets_dir: Path,
        out_dir: Path,
    ) -> BuildArtifact: ...


@runtime_checkable
class VisualCritic(Protocol):
    """Port 4: Evaluates rendered slides or IR against academic aesthetic & factual rubrics."""

    critic_id: str

    def evaluate(
        self,
        ir: PresentationIR,
        evidence: EvidenceGraph | None,
        artifact_path: Path | None,
    ) -> AuditReport: ...


@runtime_checkable
class HostBridge(Protocol):
    """Port 6: OS / Desktop integration bridge (Windows PowerPoint COM, LibreOffice, Preview surfaces)."""

    bridge_id: str

    def capabilities(self) -> dict[str, Any]: ...

    def render_pptx_to_images(self, pptx_path: Path, out_dir: Path, dpi: int = 160) -> list[Path]: ...

    def inspect_overflow(self, pptx_path: Path) -> list[dict[str, Any]]: ...

    def open_in_desktop_app(self, file_path: Path) -> dict[str, Any]: ...


class ExtensionRegistry:
    """Central upgradeable registry allowing plugins/users to swap or append engines without modifying core."""

    def __init__(self) -> None:
        self._ingestors: dict[str, SourceIngestor] = {}
        self._visuals: dict[str, VisualGenerator] = {}
        self._compilers: dict[str, TargetCompiler] = {}
        self._critics: dict[str, VisualCritic] = {}
        self._themes: dict[str, ThemePack] = {}
        self._bridges: dict[str, HostBridge] = {}

    def register_ingestor(self, ingestor: SourceIngestor) -> None:
        self._ingestors[ingestor.id] = ingestor

    def register_visual(self, gen: VisualGenerator) -> None:
        self._visuals[gen.engine_id] = gen

    def register_compiler(self, compiler: TargetCompiler) -> None:
        self._compilers[compiler.target_id] = compiler

    def register_critic(self, critic: VisualCritic) -> None:
        self._critics[critic.critic_id] = critic

    def register_theme(self, pack: ThemePack) -> None:
        self._themes[pack.id] = pack

    def register_bridge(self, bridge: HostBridge) -> None:
        self._bridges[bridge.bridge_id] = bridge

    def ingestors(self) -> list[SourceIngestor]:
        return list(self._ingestors.values())

    def visual(self, engine_id: str) -> VisualGenerator:
        if engine_id not in self._visuals:
            raise KeyError(f"Unknown visual generator '{engine_id}'. Available: {sorted(self._visuals)}")
        return self._visuals[engine_id]

    def compiler(self, target_id: str) -> TargetCompiler:
        if target_id not in self._compilers:
            raise KeyError(f"Unknown target compiler '{target_id}'. Available: {sorted(self._compilers)}")
        return self._compilers[target_id]

    def critics(self) -> list[VisualCritic]:
        return list(self._critics.values())

    def theme(self, theme_id: str) -> ThemePack:
        if theme_id in self._themes:
            return self._themes[theme_id]
        return next(iter(self._themes.values()))

    def list_themes(self) -> list[ThemePack]:
        return list(self._themes.values())

    def bridges(self) -> list[HostBridge]:
        return list(self._bridges.values())

    def snapshot_capabilities(self) -> dict[str, Any]:
        return {
            "ingestors": sorted(self._ingestors.keys()),
            "visual_generators": sorted(self._visuals.keys()),
            "target_compilers": sorted(self._compilers.keys()),
            "visual_critics": sorted(self._critics.keys()),
            "themes": sorted(self._themes.keys()),
            "host_bridges": {k: v.capabilities() for k, v in self._bridges.items()},
        }
