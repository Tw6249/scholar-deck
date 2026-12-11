"""Workspace persistence for ScholarDeck projects under <workspace>/.scholar-deck/<deck_id>/."""
from __future__ import annotations

import json
import re
import time
from pathlib import Path
from typing import Any

from .models import AuditReport, DeckSummary, EvidenceGraph, PresentationIR

_SLUG_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$")


def sanitize_deck_id(raw: str) -> str:
    s = re.sub(r"[^A-Za-z0-9._-]+", "-", (raw or "").strip()).strip("-._")
    if not s or not _SLUG_RE.match(s):
        s = f"deck-{int(time.time())}"
    return s[:64]


class DeckWorkspace:
    """Manages one deck directory: evidence.json, ir.json, audit.json, assets/, build/, snapshots/."""

    def __init__(self, workspace_root: Path, deck_id: str) -> None:
        self.workspace_root = Path(workspace_root).expanduser().resolve()
        self.deck_id = sanitize_deck_id(deck_id)
        self.root = self.workspace_root / ".scholar-deck" / self.deck_id
        self.assets_dir = self.root / "assets"
        self.build_dir = self.root / "build"
        self.snapshots_dir = self.root / "snapshots"
        self.evidence_file = self.root / "evidence.json"
        self.ir_file = self.root / "ir.json"
        self.audit_file = self.root / "audit.json"
        self.meta_file = self.root / "state.json"

    def ensure(self) -> None:
        self.assets_dir.mkdir(parents=True, exist_ok=True)
        self.build_dir.mkdir(parents=True, exist_ok=True)
        self.snapshots_dir.mkdir(parents=True, exist_ok=True)

    def save_evidence(self, graph: EvidenceGraph) -> Path:
        self.ensure()
        self.evidence_file.write_text(graph.model_dump_json(indent=2), encoding="utf-8")
        self._touch_state()
        return self.evidence_file

    def load_evidence(self) -> EvidenceGraph | None:
        if not self.evidence_file.is_file():
            return None
        return EvidenceGraph.model_validate_json(self.evidence_file.read_text(encoding="utf-8"))

    def save_ir(self, ir: PresentationIR) -> Path:
        self.ensure()
        self.ir_file.write_text(ir.model_dump_json(indent=2), encoding="utf-8")
        self._touch_state()
        return self.ir_file

    def load_ir(self) -> PresentationIR | None:
        if not self.ir_file.is_file():
            return None
        return PresentationIR.model_validate_json(self.ir_file.read_text(encoding="utf-8"))

    def save_audit(self, report: AuditReport) -> Path:
        self.ensure()
        self.audit_file.write_text(report.model_dump_json(indent=2), encoding="utf-8")
        self._touch_state()
        return self.audit_file

    def load_audit(self) -> AuditReport | None:
        if not self.audit_file.is_file():
            return None
        return AuditReport.model_validate_json(self.audit_file.read_text(encoding="utf-8"))

    def record_artifact(self, target: str, path: str) -> None:
        state = self.load_state()
        artifacts = dict(state.get("artifacts") or {})
        artifacts[target] = path
        state["artifacts"] = artifacts
        state["updated_at"] = time.time()
        self.ensure()
        self.meta_file.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")

    def record_snapshots(self, target: str, slides: list[str], contact_sheet: str | None) -> None:
        state = self.load_state()
        snaps = dict(state.get("snapshots") or {})
        snaps[target] = slides
        sheets = dict(state.get("contact_sheets") or {})
        if contact_sheet:
            sheets[target] = contact_sheet
        state["snapshots"] = snaps
        state["contact_sheets"] = sheets
        state["updated_at"] = time.time()
        self.ensure()
        self.meta_file.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")

    def load_state(self) -> dict[str, Any]:
        if not self.meta_file.is_file():
            return {}
        try:
            return json.loads(self.meta_file.read_text(encoding="utf-8"))
        except Exception:
            return {}

    def _touch_state(self) -> None:
        state = self.load_state()
        state["updated_at"] = time.time()
        self.meta_file.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")

    def summary(self) -> DeckSummary:
        ir = self.load_ir()
        ev = self.load_evidence()
        audit = self.load_audit()
        state = self.load_state()
        artifacts = {k: v for k, v in (state.get("artifacts") or {}).items() if Path(v).is_file()}
        snapshots = {
            k: [s for s in lst if Path(s).is_file()]
            for k, lst in (state.get("snapshots") or {}).items()
        }
        units = ir.units if ir else []
        main_cnt = len([u for u in units if u.role != "backup"])
        bak_cnt = len([u for u in units if u.role == "backup"])
        ev_cnt = (
            len(ev.items) + len(ev.figures) + len(ev.tables) + len(ev.formulas) + len(ev.code_anchors)
            if ev
            else 0
        )
        return DeckSummary(
            deck_id=self.deck_id,
            title=(ir.meta.title if ir else (ev.title if ev else self.deck_id)),
            genre=(ir.meta.genre if ir else "phd-defense"),
            theme_id=(ir.meta.theme_id if ir else "klein-academic"),
            unit_count=len(units),
            main_count=main_cnt,
            backup_count=bak_cnt,
            estimated_minutes=round(ir.total_main_seconds() / 60.0, 1) if ir else 0.0,
            evidence_count=ev_cnt,
            artifacts=artifacts,
            snapshots=snapshots,
            last_audit_passed=audit.passed if audit else None,
            last_audit_score=audit.score if audit else None,
            updated_at=float(state.get("updated_at") or 0.0),
        )


def list_workspace_decks(workspace_root: Path) -> list[DeckSummary]:
    base = Path(workspace_root).expanduser().resolve() / ".scholar-deck"
    if not base.is_dir():
        return []
    out: list[DeckSummary] = []
    for child in sorted(base.iterdir()):
        if not child.is_dir():
            continue
        if not any((child / f).is_file() for f in ("ir.json", "evidence.json", "state.json")):
            continue
        try:
            out.append(DeckWorkspace(workspace_root, child.name).summary())
        except Exception:
            continue
    out.sort(key=lambda d: d.updated_at, reverse=True)
    return out
