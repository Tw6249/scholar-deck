"""ScholarDeck Unified CLI: 100% parity with all 10 MCP tools + runtime doctor + multi-agent installer.

Every workflow action outputs clean UTF-8 JSON to stdout and runs on the exact same
`ScholarDeckService` core as the MCP server and Phynoma Workbench REST API.

This guarantees ANY AI agent (even without MCP support or dynamic MCP forwarding)
can execute the full ScholarDeck pipeline via shell commands with zero feature loss.
"""
from __future__ import annotations

import argparse
import importlib.util
import json
import os
import sys
from pathlib import Path
from typing import Any

from .agent_installer import (
    AGENT_TARGET_BY_ID,
    expand_target_selection,
    install_to_agent,
    list_agent_targets,
    resolve_plugin_assets_root,
    uninstall_from_agent,
)
from .qa import (
    duplicate_template_slide,
    extract_pptx_markdown,
    inspect_pptx_layout_metrics,
    validate_pptx_file,
)
from .service import ScholarDeckService


def _ensure_utf8_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            if hasattr(stream, "reconfigure"):
                stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def _default_workspace(workspace_root: str | None) -> str:
    if workspace_root and workspace_root.strip():
        return workspace_root.strip()
    return os.environ.get("SCHOLAR_DECK_WORKSPACE") or os.getcwd()


def _load_json_payload(
    *,
    file_path: str | None = None,
    raw_json: str | None = None,
    from_stdin: bool = False,
    label: str = "JSON payload",
) -> dict[str, Any]:
    text: str | None = None
    if file_path:
        text = Path(file_path).expanduser().read_text(encoding="utf-8")
    elif raw_json is not None:
        text = raw_json
    elif from_stdin or (not sys.stdin.isatty()):
        text = sys.stdin.read()
    if text is None or not text.strip():
        raise ValueError(f"Missing {label}: provide --*-file, --*-json, or pipe JSON via --stdin.")
    parsed = json.loads(text)
    if not isinstance(parsed, dict):
        raise ValueError(f"Expected a JSON object for {label}, got {type(parsed).__name__}.")
    return parsed


def _parse_targets(raw: str | list[str] | None, default: list[str]) -> list[str]:
    if not raw:
        return list(default)
    items = [raw] if isinstance(raw, str) else list(raw)
    out: list[str] = []
    for item in items:
        for tok in str(item).split(","):
            t = tok.strip()
            if t and t not in out:
                out.append(t)
    return out or list(default)


def dispatch_tool_call(
    svc: ScholarDeckService,
    tool_name: str,
    arguments: dict[str, Any],
    *,
    workspace_override: str | None = None,
) -> dict[str, Any]:
    """Dispatch any of the 10 canonical ScholarDeck tool names with identical MCP JSON schema."""
    name = (tool_name or "").strip()
    args = dict(arguments or {})
    ws = _default_workspace(workspace_override or str(args.get("workspace_root") or ""))

    if name == "ingest_project_sources":
        return svc.ingest_project_sources(
            ws,
            list(args.get("source_paths") or []),
            deck_id=str(args.get("deck_id") or ""),
            title=str(args.get("title") or ""),
        )
    if name == "analyze_template_deck":
        return svc.analyze_template_deck(str(args["template_path"]))
    if name == "validate_and_preview_ir":
        ir_raw = args["ir_json"] if "ir_json" in args else args
        payload = json.loads(ir_raw) if isinstance(ir_raw, str) else ir_raw
        return svc.validate_and_preview_ir(ws, payload)
    if name == "generate_data_chart":
        spec_raw = args["spec_json"] if "spec_json" in args else args.get("spec")
        spec = json.loads(spec_raw) if isinstance(spec_raw, str) else spec_raw
        return svc.generate_data_chart(
            ws,
            str(args["deck_id"]),
            spec,
            theme_id=str(args.get("theme_id") or "klein-academic"),
        )
    if name == "generate_vector_diagram":
        spec_raw = args["spec_json"] if "spec_json" in args else args.get("spec")
        spec = json.loads(spec_raw) if isinstance(spec_raw, str) else spec_raw
        return svc.generate_vector_diagram(
            ws,
            str(args["deck_id"]),
            spec,
            theme_id=str(args.get("theme_id") or "klein-academic"),
        )
    if name == "annotate_source_figure":
        spec_raw = args["spec_json"] if "spec_json" in args else args.get("spec")
        spec = json.loads(spec_raw) if isinstance(spec_raw, str) else spec_raw
        return svc.annotate_source_figure(
            ws,
            str(args["deck_id"]),
            spec,
            theme_id=str(args.get("theme_id") or "klein-academic"),
        )
    if name == "compile_presentation":
        targets = _parse_targets(args.get("targets"), ["pptx", "typst", "guide"])
        return svc.compile_presentation(
            ws,
            str(args["deck_id"]),
            targets=targets,
            apply_morph=bool(args.get("apply_morph", False)),
            render_snapshots=bool(args.get("render_snapshots", True)),
        )
    if name == "run_static_audit":
        return svc.run_static_audit(
            ws,
            str(args["deck_id"]),
            check_com_overflow=bool(args.get("check_com_overflow", True)),
        )
    if name == "render_visual_snapshots":
        return svc.render_visual_snapshots(
            ws,
            str(args["deck_id"]),
            target=str(args.get("target") or "pptx"),
            dpi=int(args.get("dpi") or 160),
        )
    if name == "patch_slide_and_sync":
        patch_raw = args["patch_json"] if "patch_json" in args else args.get("patch")
        patch = json.loads(patch_raw) if isinstance(patch_raw, str) else patch_raw
        targets = _parse_targets(args.get("recompile_targets"), ["pptx", "typst", "guide"])
        return svc.patch_slide_and_sync(
            ws,
            str(args["deck_id"]),
            str(args["unit_id"]),
            patch,
            recompile_targets=targets,
            open_in_powerpoint=bool(args.get("open_in_powerpoint", False)),
        )
    raise ValueError(
        f"Unknown ScholarDeck tool '{tool_name}'. Supported: "
        "ingest_project_sources, analyze_template_deck, validate_and_preview_ir, "
        "generate_data_chart, generate_vector_diagram, annotate_source_figure, "
        "compile_presentation, run_static_audit, render_visual_snapshots, patch_slide_and_sync."
    )


def _doctor_report() -> dict[str, Any]:
    if args.cmd == "inspect-pptx":
        print(extract_pptx_markdown(Path(args.pptx_path)))
        return
    if args.cmd == "validate-pptx":
        p = Path(args.pptx_path)
        orig = Path(args.original) if args.original else None
        issues = validate_pptx_file(p, original_template=orig, run_xsd=not bool(args.no_xsd))
        metrics = inspect_pptx_layout_metrics(p)
        _emit_json({
            "ok": not any(i.severity == "error" for i in issues),
            "pptx_path": str(p.resolve()),
            "metrics": metrics,
            "issues": [i.model_dump() for i in issues],
        })
        return
    if args.cmd == "clone-slide":
        _emit_json(
            duplicate_template_slide(
                Path(args.target_path),
                args.source_slide,
                after_slide=args.after,
                output_pptx=Path(args.output) if args.output else None,
            )
        )
        return

    svc = ScholarDeckService()
    mcp_ready = bool(
        importlib.util.find_spec("mcp.server.mcpserver") or importlib.util.find_spec("mcp.server.fastmcp")
    )
    assets_root = resolve_plugin_assets_root()
    return {
        "python": sys.executable,
        "cli_command": f'"{sys.executable}" -m scholar_deck.cli',
        "mcp_available": mcp_ready,
        "assets_root": str(assets_root),
        "skill_available": (assets_root / "skills" / "scholar-deck" / "SKILL.md").is_file(),
        "capabilities": svc.capabilities(),
        "agents": list_agent_targets(),
    }


def _emit_json(data: Any) -> None:
    print(json.dumps(data, indent=2, ensure_ascii=False))


def _add_ws_arg(p: argparse.ArgumentParser) -> None:
    p.add_argument(
        "--workspace",
        "-w",
        dest="workspace",
        default="",
        help="Workspace root directory (default: $SCHOLAR_DECK_WORKSPACE or cwd).",
    )


def _add_json_input_args(p: argparse.ArgumentParser, prefix: str) -> None:
    p.add_argument(f"--{prefix}-file", dest="json_file", default=None, help=f"Path to JSON file for {prefix}.")
    p.add_argument(f"--{prefix}-json", dest="json_raw", default=None, help=f"Inline JSON string for {prefix}.")
    p.add_argument("--stdin", action="store_true", help=f"Read {prefix} JSON from stdin.")


def main(argv: list[str] | None = None) -> None:
    _ensure_utf8_stdio()
    target_choices = ["auto", "all", *AGENT_TARGET_BY_ID.keys()]
    parser = argparse.ArgumentParser(
        prog="scholar-deck",
        description="ScholarDeck unified CLI (10 presentation workflow commands + doctor + multi-agent installer)",
    )
    sub = parser.add_subparsers(dest="cmd", required=True)

    # ---------- Diagnostics & Multi-Agent Management ----------
    sub.add_parser(
        "doctor",
        help="Check dual-engine runtimes, MCP availability, Windows PowerPoint COM, and detected agents",
    )
    sub.add_parser(
        "targets",
        help="List all supported external AI agents and their ScholarDeck installation status",
    )

    inst = sub.add_parser(
        "install",
        help="Install ScholarDeck Skill (+ optional MCP server config) into one or more AI agents",
    )
    inst.add_argument(
        "--target",
        action="append",
        default=None,
        help=f"Target agent(s) (repeatable or comma-separated): {', '.join(target_choices)}. Default: auto.",
    )
    inst.add_argument(
        "--mode",
        choices=["full", "cli"],
        default="full",
        help="'full' installs both SKILL.md (with CLI fallback) and MCP config; 'cli' installs SKILL.md only (zero MCP, works without restarting agent).",
    )
    inst.add_argument(
        "--python",
        dest="python_exe",
        default=None,
        help="Override Python executable written into agent MCP/Skill configs (default: current sys.executable).",
    )

    uninst = sub.add_parser(
        "uninstall",
        help="Remove ScholarDeck MCP server + SKILL.md from one or more AI agents",
    )
    uninst.add_argument(
        "--target",
        action="append",
        required=True,
        help=f"Target agent(s) to uninstall from (repeatable or comma-separated): all, {', '.join(AGENT_TARGET_BY_ID.keys())}",
    )

    # ---------- Workspace Inspection ----------
    p_list = sub.add_parser("list", help="List ScholarDeck projects under <workspace>/.scholar-deck/")
    _add_ws_arg(p_list)
    sub.add_parser("themes", help="List available built-in and user ThemePacks")

    # ---------- Generic MCP-Parity Dispatcher ----------
    p_call = sub.add_parser(
        "call",
        help="Invoke any of the 10 canonical ScholarDeck tools by exact MCP name with a JSON payload",
    )
    p_call.add_argument("tool_name", help="Exact tool name (e.g. ingest_project_sources, validate_and_preview_ir, compile_presentation)")
    _add_ws_arg(p_call)
    _add_json_input_args(p_call, "args")

    # ---------- 10 First-Class Ergonomic Workflow Subcommands ----------
    # 1. ingest
    p_ing = sub.add_parser("ingest", help="Ingest papers (LaTeX/PDF/Markdown) and codebases into EvidenceGraph")
    _add_ws_arg(p_ing)
    p_ing.add_argument("--deck-id", default="", help="Optional deck ID slug")
    p_ing.add_argument("--title", default="", help="Optional presentation title override")
    p_ing.add_argument("source_paths", nargs="+", help="One or more source file/directory paths")

    # 2. analyze-template
    p_tpl = sub.add_parser("analyze-template", help="Extract ThemeTokens and layout placeholders from a .pptx/.potx template")
    p_tpl.add_argument("template_path", help="Path to template .pptx or .potx file")

    # 3. validate-ir
    p_ir = sub.add_parser("validate-ir", help="Validate and save PresentationIR JSON and run static pre-flight audit")
    _add_ws_arg(p_ir)
    _add_json_input_args(p_ir, "ir")

    # 4. chart
    p_chart = sub.add_parser("chart", help="Generate a publication-grade Matplotlib scientific chart")
    _add_ws_arg(p_chart)
    p_chart.add_argument("--deck-id", required=True)
    p_chart.add_argument("--theme-id", default="klein-academic")
    _add_json_input_args(p_chart, "spec")

    # 5. diagram
    p_diag = sub.add_parser("diagram", help="Synthesize a layered vector architecture/pipeline diagram (SVG + PNG)")
    _add_ws_arg(p_diag)
    p_diag.add_argument("--deck-id", required=True)
    p_diag.add_argument("--theme-id", default="klein-academic")
    _add_json_input_args(p_diag, "spec")

    # 6. annotate-figure
    p_ann = sub.add_parser("annotate-figure", help="Crop and annotate a source PDF/paper figure with callouts")
    _add_ws_arg(p_ann)
    p_ann.add_argument("--deck-id", required=True)
    p_ann.add_argument("--theme-id", default="klein-academic")
    _add_json_input_args(p_ann, "spec")

    # 7. compile
    p_comp = sub.add_parser("compile", help="Compile PresentationIR into dual-engine PPTX + Typst PDF + Presenter's Guide")
    _add_ws_arg(p_comp)
    p_comp.add_argument("--deck-id", required=True)
    p_comp.add_argument("--targets", default="pptx,typst,guide", help="Comma-separated targets: pptx,typst,guide,poster,brief,slidev")
    p_comp.add_argument("--apply-morph", action="store_true", help="Apply native PowerPoint Morph transitions (Windows)")
    p_comp.add_argument("--no-snapshots", action="store_true", help="Skip rendering PNG visual snapshots")

    # 8. audit
    p_aud = sub.add_parser("audit", help="Run OOXML, WCAG AA, Assertion-Evidence, grounding, and COM overflow audit")
    _add_ws_arg(p_aud)
    p_aud.add_argument("--deck-id", required=True)
    p_aud.add_argument("--no-com-overflow", action="store_true", help="Skip Windows PowerPoint COM text overflow inspection")

    # 9. snapshots
    p_snap = sub.add_parser("snapshots", help="Render per-slide PNGs and 3-column contact sheet for visual QA")
    _add_ws_arg(p_snap)
    p_snap.add_argument("--deck-id", required=True)
    p_snap.add_argument("--target", default="pptx", help="Target artifact to render (pptx, typst, guide, poster, brief)")
    p_snap.add_argument("--dpi", type=int, default=160)

    # 10. patch
    p_patch = sub.add_parser("patch", help="Patch a single PresentationUnit, recompile, and re-audit")
    _add_ws_arg(p_patch)
    p_patch.add_argument("--deck-id", required=True)
    p_patch.add_argument("--unit-id", required=True)
    p_patch.add_argument("--targets", default="pptx,typst,guide", help="Comma-separated targets to recompile")
    p_patch.add_argument("--open-in-powerpoint", action="store_true")
    _add_json_input_args(p_patch, "patch")

    # 11. OOXML Content QA & ISO XSD / Template Surgery Commands (absorbed from Claude Code pptx skill)
    p_insp = sub.add_parser("inspect-pptx", help="Extract all slide text, tables, charts, symbol fonts, and notes as Markdown")
    p_insp.add_argument("pptx_path", help="Path to .pptx or .potx file")

    p_valp = sub.add_parser("validate-pptx", help="Run native OOXML + ISO/IEC 29500 XSD validation and cross-slide metrics on any .pptx")
    p_valp.add_argument("pptx_path", help="Path to .pptx file")
    p_valp.add_argument("--original", default=None, help="Optional original template .pptx/.potx baseline for diff XSD checks")
    p_valp.add_argument("--no-xsd", action="store_true", help="Skip external ISO XSD schema validation")

    p_clone = sub.add_parser("clone-slide", help="Losslessly duplicate a slide or layout in a .pptx or unpacked OOXML folder")
    p_clone.add_argument("target_path", help="Path to .pptx file or unpacked directory")
    p_clone.add_argument("source_slide", help="Source slide XML name (e.g. slide2.xml or slideLayout3.xml)")
    p_clone.add_argument("--after", default=None, help="Insert after this slide XML (e.g. slide2.xml)")
    p_clone.add_argument("-o", "--output", default=None, help="Output .pptx path (required to avoid overwriting input .pptx)")

    args = parser.parse_args(argv)

    if args.cmd == "doctor":
        _emit_json(_doctor_report())
        return
    if args.cmd == "targets":
        _emit_json({"targets": list_agent_targets()})
        return
    if args.cmd == "install":
        selected = expand_target_selection(args.target or ["auto"])
        results = [install_to_agent(t, python_exe=args.python_exe, mode=args.mode) for t in selected]
        _emit_json({"ok": True, "mode": args.mode, "installed": results})
        return
    if args.cmd == "uninstall":
        selected = expand_target_selection(args.target)
        results = [uninstall_from_agent(t) for t in selected]
        _emit_json({"ok": True, "uninstalled": results})
        return

    if args.cmd == "inspect-pptx":
        print(extract_pptx_markdown(Path(args.pptx_path)))
        return
    if args.cmd == "validate-pptx":
        p = Path(args.pptx_path)
        orig = Path(args.original) if args.original else None
        issues = validate_pptx_file(p, original_template=orig, run_xsd=not bool(args.no_xsd))
        metrics = inspect_pptx_layout_metrics(p)
        _emit_json({
            "ok": not any(i.severity == "error" for i in issues),
            "pptx_path": str(p.resolve()),
            "metrics": metrics,
            "issues": [i.model_dump() for i in issues],
        })
        return
    if args.cmd == "clone-slide":
        _emit_json(
            duplicate_template_slide(
                Path(args.target_path),
                args.source_slide,
                after_slide=args.after,
                output_pptx=Path(args.output) if args.output else None,
            )
        )
        return

    svc = ScholarDeckService()

    if args.cmd == "list":
        ws = _default_workspace(args.workspace)
        _emit_json({"workspace_root": ws, "decks": svc.list_decks(ws)})
        return
    if args.cmd == "themes":
        _emit_json({"themes": svc.list_themes()})
        return
    if args.cmd == "call":
        payload = _load_json_payload(
            file_path=args.json_file,
            raw_json=args.json_raw,
            from_stdin=args.stdin,
            label=f"arguments for {args.tool_name}",
        )
        _emit_json(dispatch_tool_call(svc, args.tool_name, payload, workspace_override=args.workspace or None))
        return
    if args.cmd == "ingest":
        _emit_json(
            svc.ingest_project_sources(
                _default_workspace(args.workspace),
                args.source_paths,
                deck_id=args.deck_id,
                title=args.title,
            )
        )
        return
    if args.cmd == "analyze-template":
        _emit_json(svc.analyze_template_deck(args.template_path))
        return
    if args.cmd == "validate-ir":
        payload = _load_json_payload(
            file_path=args.json_file,
            raw_json=args.json_raw,
            from_stdin=args.stdin,
            label="PresentationIR",
        )
        _emit_json(svc.validate_and_preview_ir(_default_workspace(args.workspace), payload))
        return
    if args.cmd == "chart":
        spec = _load_json_payload(
            file_path=args.json_file,
            raw_json=args.json_raw,
            from_stdin=args.stdin,
            label="chart spec",
        )
        _emit_json(svc.generate_data_chart(_default_workspace(args.workspace), args.deck_id, spec, theme_id=args.theme_id))
        return
    if args.cmd == "diagram":
        spec = _load_json_payload(
            file_path=args.json_file,
            raw_json=args.json_raw,
            from_stdin=args.stdin,
            label="diagram spec",
        )
        _emit_json(svc.generate_vector_diagram(_default_workspace(args.workspace), args.deck_id, spec, theme_id=args.theme_id))
        return
    if args.cmd == "annotate-figure":
        spec = _load_json_payload(
            file_path=args.json_file,
            raw_json=args.json_raw,
            from_stdin=args.stdin,
            label="annotation spec",
        )
        _emit_json(svc.annotate_source_figure(_default_workspace(args.workspace), args.deck_id, spec, theme_id=args.theme_id))
        return
    if args.cmd == "compile":
        _emit_json(
            svc.compile_presentation(
                _default_workspace(args.workspace),
                args.deck_id,
                targets=_parse_targets(args.targets, ["pptx", "typst", "guide"]),
                apply_morph=bool(args.apply_morph),
                render_snapshots=not bool(args.no_snapshots),
            )
        )
        return
    if args.cmd == "audit":
        _emit_json(
            svc.run_static_audit(
                _default_workspace(args.workspace),
                args.deck_id,
                check_com_overflow=not bool(args.no_com_overflow),
            )
        )
        return
    if args.cmd == "snapshots":
        _emit_json(
            svc.render_visual_snapshots(
                _default_workspace(args.workspace),
                args.deck_id,
                target=args.target,
                dpi=int(args.dpi),
            )
        )
        return
    if args.cmd == "patch":
        patch = _load_json_payload(
            file_path=args.json_file,
            raw_json=args.json_raw,
            from_stdin=args.stdin,
            label="slide patch",
        )
        _emit_json(
            svc.patch_slide_and_sync(
                _default_workspace(args.workspace),
                args.deck_id,
                args.unit_id,
                patch,
                recompile_targets=_parse_targets(args.targets, ["pptx", "typst", "guide"]),
                open_in_powerpoint=bool(args.open_in_powerpoint),
            )
        )
        return


if __name__ == "__main__":
    main()
