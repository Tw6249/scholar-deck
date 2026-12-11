"""Universal multi-agent installer & detector for ScholarDeck (MCP + SKILL.md).

Supports installing/uninstalling ScholarDeck into:
- Antigravity (~/.gemini/config/plugins/scholar-deck/)
- Claude Code (~/.claude.json + ~/.claude/skills/scholar-deck/)
- OpenAI Codex (~/.codex/config.toml + ~/.codex/skills/scholar-deck/ & ~/.agents/skills/scholar-deck/)
- Cursor (~/.cursor/mcp.json + ~/.cursor/skills/scholar-deck/)
- Gemini CLI (~/.gemini/settings.json + ~/.gemini/skills/scholar-deck/)
- OpenCode (~/.config/opencode/opencode.json + ~/.config/opencode/skills/scholar-deck/)
- Windsurf (~/.codeium/windsurf/mcp_config.json)
- VS Code (<AppData>/Code/User/mcp.json)
- DeepSeek Harness (~/.dsh/mcp.json)
- Standard Agents Directory (~/.agents/mcp.json + ~/.agents/skills/scholar-deck/)
"""
from __future__ import annotations

import json
import os
import re
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

SERVER_NAME = "scholar-deck"


@dataclass(frozen=True)
class AgentTargetSpec:
    id: str
    name: str
    name_zh: str
    config_rel: str
    skill_rel: str | None
    kind: str  # plugin_bundle | json_mcpServers | json_servers | json_opencode | toml_codex
    detect_paths: tuple[str, ...]
    detect_commands: tuple[str, ...] = ()


def _app_config_dir(app_name: str, home: Path) -> Path:
    if sys.platform == "win32":
        appdata = os.environ.get("APPDATA")
        base = Path(appdata) if appdata else (home / "AppData" / "Roaming")
        return base / app_name
    if sys.platform == "darwin":
        return home / "Library" / "Application Support" / app_name
    xdg = os.environ.get("XDG_CONFIG_HOME")
    base = Path(xdg) if xdg else (home / ".config")
    return base / app_name


def _resolve_target_paths(spec: AgentTargetSpec, home: Path) -> tuple[Path, Path | None]:
    if spec.id == "vscode":
        cfg = _app_config_dir("Code", home) / "User" / "mcp.json"
        return cfg, None
    if spec.id == "opencode":
        xdg = os.environ.get("XDG_CONFIG_HOME")
        base = Path(xdg) if xdg else (home / ".config")
        cfg = base / "opencode" / "opencode.json"
        skill = base / "opencode" / "skills" / SERVER_NAME
        return cfg, skill
    cfg = home / spec.config_rel
    skill = (home / spec.skill_rel) if spec.skill_rel else None
    return cfg, skill


AGENT_TARGETS: tuple[AgentTargetSpec, ...] = (
    AgentTargetSpec(
        id="antigravity",
        name="Antigravity",
        name_zh="Antigravity",
        config_rel=".gemini/config/plugins/scholar-deck/mcp_config.json",
        skill_rel=".gemini/config/plugins/scholar-deck/skills/scholar-deck",
        kind="plugin_bundle",
        detect_paths=(".gemini/antigravity", ".gemini/config"),
        detect_commands=("agy",),
    ),
    AgentTargetSpec(
        id="claude",
        name="Claude Code",
        name_zh="Claude Code",
        config_rel=".claude.json",
        skill_rel=".claude/skills/scholar-deck",
        kind="json_mcpServers",
        detect_paths=(".claude", ".claude.json"),
        detect_commands=("claude",),
    ),
    AgentTargetSpec(
        id="codex",
        name="OpenAI Codex",
        name_zh="OpenAI Codex",
        config_rel=".codex/config.toml",
        skill_rel=".codex/skills/scholar-deck",
        kind="toml_codex",
        detect_paths=(".codex",),
        detect_commands=("codex",),
    ),
    AgentTargetSpec(
        id="cursor",
        name="Cursor",
        name_zh="Cursor",
        config_rel=".cursor/mcp.json",
        skill_rel=".cursor/skills/scholar-deck",
        kind="json_mcpServers",
        detect_paths=(".cursor",),
        detect_commands=("cursor", "cursor-agent"),
    ),
    AgentTargetSpec(
        id="gemini",
        name="Gemini CLI",
        name_zh="Gemini CLI",
        config_rel=".gemini/settings.json",
        skill_rel=".gemini/skills/scholar-deck",
        kind="json_mcpServers",
        detect_paths=(".gemini/settings.json", ".gemini"),
        detect_commands=("gemini",),
    ),
    AgentTargetSpec(
        id="opencode",
        name="OpenCode",
        name_zh="OpenCode",
        config_rel=".config/opencode/opencode.json",
        skill_rel=".config/opencode/skills/scholar-deck",
        kind="json_opencode",
        detect_paths=(".config/opencode", ".opencode"),
        detect_commands=("opencode",),
    ),
    AgentTargetSpec(
        id="windsurf",
        name="Windsurf",
        name_zh="Windsurf",
        config_rel=".codeium/windsurf/mcp_config.json",
        skill_rel=None,
        kind="json_mcpServers",
        detect_paths=(".codeium/windsurf", ".windsurf"),
        detect_commands=("windsurf",),
    ),
    AgentTargetSpec(
        id="vscode",
        name="VS Code (Copilot MCP)",
        name_zh="VS Code (Copilot MCP)",
        config_rel="Code/User/mcp.json",
        skill_rel=None,
        kind="json_servers",
        detect_paths=(".vscode",),
        detect_commands=("code",),
    ),
    AgentTargetSpec(
        id="dsh",
        name="DeepSeek Harness",
        name_zh="DeepSeek Harness",
        config_rel=".dsh/mcp.json",
        skill_rel=None,
        kind="json_mcpServers",
        detect_paths=(".dsh",),
        detect_commands=("dsh",),
    ),
    AgentTargetSpec(
        id="agents",
        name="Standard Agents (~/.agents)",
        name_zh="通用 Agents 目录 (~/.agents)",
        config_rel=".agents/mcp.json",
        skill_rel=".agents/skills/scholar-deck",
        kind="json_mcpServers",
        detect_paths=(".agents",),
        detect_commands=(),
    ),
)

AGENT_TARGET_BY_ID: dict[str, AgentTargetSpec] = {spec.id: spec for spec in AGENT_TARGETS}


def resolve_plugin_assets_root(explicit_root: Path | str | None = None) -> Path:
    """Locate the directory containing `skills/scholar-deck/SKILL.md`, `plugin.json`, and `assets/`.

    Works identically in:
    - source repository (`plugins/scholar-deck`)
    - packaged Phynoma Desktop / VS Code resources (`resources/plugins/scholar-deck`)
    - pip editable install
    - standalone wheel install (`site-packages/scholar_deck/_bundle`)
    """
    candidates: list[Path] = []
    if explicit_root is not None:
        candidates.append(Path(explicit_root).expanduser().resolve())
    pkg_dir = Path(__file__).resolve().parent
    candidates.append(pkg_dir.parent)          # repo / editable / resources/plugins/scholar-deck
    candidates.append(pkg_dir / "_bundle")     # standalone wheel bundled assets
    candidates.append(Path(sys.prefix) / "share" / SERVER_NAME)
    for cand in candidates:
        if (cand / "skills" / SERVER_NAME / "SKILL.md").is_file():
            return cand
    return candidates[0]


def build_mcp_server_entry(
    *,
    python_exe: str | None = None,
    plugin_root: Path | str | None = None,
    isolated_runtime: bool | None = None,
) -> dict[str, Any]:
    """Build standard stdio MCP server spec pointing to a working Python executable."""
    py = str(python_exe or sys.executable)
    env: dict[str, str] = {"PYTHONUTF8": "1"}
    if plugin_root is not None:
        p = Path(plugin_root).expanduser().resolve()
        if (p / "scholar_deck" / "__init__.py").is_file():
            env["PYTHONPATH"] = str(p)
    else:
        repo_root = Path(__file__).resolve().parents[1]
        if (repo_root / "scholar_deck" / "__init__.py").is_file() and repo_root.name != "site-packages":
            env["PYTHONPATH"] = str(repo_root)
    if isolated_runtime is None:
        isolated_runtime = os.environ.get("PYTHONNOUSERSITE") == "1"
    if isolated_runtime:
        env["PYTHONNOUSERSITE"] = "1"
    return {
        "command": py,
        "args": ["-m", "scholar_deck.mcp_server"],
        "env": env,
    }


def _atomic_write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(text, encoding="utf-8")
    tmp.replace(path)


def _read_json_dict(path: Path) -> dict[str, Any]:
    if not path.is_file():
        return {}
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
        return raw if isinstance(raw, dict) else {}
    except (OSError, ValueError):
        return {}


def _strip_codex_scholar_deck_toml(toml_text: str) -> str:
    """Remove only `[mcp_servers."scholar-deck"]` and its sub-tables, preserving all other config."""
    kept: list[str] = []
    skipping = False
    section_re = re.compile(r"^\[([^\]]+)\]\s*$")
    target_prefixes = (
        f'mcp_servers."{SERVER_NAME}"',
        f"mcp_servers.'{SERVER_NAME}'",
        f"mcp_servers.{SERVER_NAME}",
    )
    for line in toml_text.splitlines():
        s = line.strip()
        m = section_re.match(s)
        if m:
            sect = m.group(1).strip()
            skipping = any(sect == p or sect.startswith(p + ".") for p in target_prefixes)
        if not skipping:
            kept.append(line)
    return "\n".join(kept).rstrip()


def _format_codex_scholar_deck_toml(entry: dict[str, Any]) -> str:
    tbl = json.dumps(SERVER_NAME)
    lines = [
        f"[mcp_servers.{tbl}]",
        f"command = {json.dumps(str(entry['command']))}",
        f"args = {json.dumps([str(a) for a in (entry.get('args') or [])], ensure_ascii=False)}",
    ]
    env_map = entry.get("env")
    if isinstance(env_map, dict) and env_map:
        lines.append(f"[mcp_servers.{tbl}.env]")
        for k, v in env_map.items():
            if k:
                lines.append(f"{json.dumps(str(k))} = {json.dumps(str(v))}")
    return "\n".join(lines)


_RUNTIME_MARKER_START = "<!-- scholar-deck-local-runtime:start -->"
_RUNTIME_MARKER_END = "<!-- scholar-deck-local-runtime:end -->"


def _render_runtime_footer(entry: dict[str, Any]) -> str:
    py = str(entry.get("command") or sys.executable)
    env_map = entry.get("env") if isinstance(entry.get("env"), dict) else {}
    pp = str(env_map.get("PYTHONPATH") or "").strip()
    lines = [
        _RUNTIME_MARKER_START,
        "## Local Runtime Command (Auto-Configured)",
        "",
        "If `mcp__scholar-deck__*` is not exposed in your current session, run the unified ScholarDeck CLI directly using this pre-configured zero-dependency Python runtime:",
        "",
        "```bash",
        f'"{py}" -m scholar_deck.cli doctor',
        f'"{py}" -m scholar_deck.cli ingest -w "<workspace>" --deck-id <id> <source_paths...>',
        f'"{py}" -m scholar_deck.cli validate-ir -w "<workspace>" --ir-file "<ir.json>"',
        f'"{py}" -m scholar_deck.cli compile -w "<workspace>" --deck-id <id> --targets pptx,typst,guide',
        "```",
    ]
    if pp:
        lines.extend([
            "",
            f"- Set `PYTHONPATH={pp}` if `scholar_deck` is not installed in site-packages.",
        ])
    lines.append(_RUNTIME_MARKER_END)
    return "\n".join(lines) + "\n"


def _copy_skill_tree(
    assets_root: Path,
    dest_skill_dir: Path,
    *,
    runtime_entry: dict[str, Any] | None = None,
) -> bool:
    src_skill = assets_root / "skills" / SERVER_NAME
    if not src_skill.is_dir():
        return False
    dest_skill_dir.parent.mkdir(parents=True, exist_ok=True)
    shutil.copytree(src_skill, dest_skill_dir, dirs_exist_ok=True)
    if runtime_entry is not None:
        skill_md = dest_skill_dir / "SKILL.md"
        if skill_md.is_file():
            raw = skill_md.read_text(encoding="utf-8")
            pattern = re.compile(
                re.escape(_RUNTIME_MARKER_START) + r"[\s\S]*?" + re.escape(_RUNTIME_MARKER_END) + r"\s*",
                re.MULTILINE,
            )
            cleaned = pattern.sub("", raw).rstrip()
            _atomic_write_text(skill_md, cleaned + "\n\n" + _render_runtime_footer(runtime_entry))
    return True


def _is_target_detected(spec: AgentTargetSpec, home: Path, cfg_path: Path) -> bool:
    if cfg_path.is_file() or cfg_path.parent.is_dir() and spec.id in ("vscode", "opencode"):
        if spec.id == "vscode":
            if (_app_config_dir("Code", home) / "User").is_dir():
                return True
        elif cfg_path.is_file():
            return True
    for rel in spec.detect_paths:
        if (home / rel).exists():
            return True
    for cmd in spec.detect_commands:
        if shutil.which(cmd):
            return True
    return False


def _is_target_installed(spec: AgentTargetSpec, cfg_path: Path) -> bool:
    if not cfg_path.is_file():
        return False
    if spec.kind == "toml_codex":
        try:
            text = cfg_path.read_text(encoding="utf-8", errors="replace")
        except OSError:
            return False
        return bool(re.search(r'(?m)^\s*\[mcp_servers\.(?:"|\')?scholar-deck(?:"|\')?\]', text))
    data = _read_json_dict(cfg_path)
    if spec.kind == "json_servers":
        servers = data.get("servers")
        return isinstance(servers, dict) and SERVER_NAME in servers
    if spec.kind == "json_opencode":
        mcp = data.get("mcp")
        return isinstance(mcp, dict) and SERVER_NAME in mcp
    servers = data.get("mcpServers")
    return isinstance(servers, dict) and SERVER_NAME in servers


def list_agent_targets(
    *,
    home: Path | str | None = None,
) -> list[dict[str, Any]]:
    """Inspect all supported external agents on this machine and report detection + install status."""
    h = Path(home).expanduser() if home is not None else Path.home()
    out: list[dict[str, Any]] = []
    for spec in AGENT_TARGETS:
        cfg_path, skill_path = _resolve_target_paths(spec, h)
        detected = _is_target_detected(spec, h, cfg_path)
        mcp_installed = _is_target_installed(spec, cfg_path)
        skill_installed = bool(skill_path and (skill_path / "SKILL.md").is_file())
        if mcp_installed and skill_installed:
            install_mode = "full"
        elif mcp_installed:
            install_mode = "mcp"
        elif skill_installed:
            install_mode = "cli"
        else:
            install_mode = "none"
        out.append({
            "id": spec.id,
            "name": spec.name,
            "name_zh": spec.name_zh,
            "detected": detected,
            "installed": bool(mcp_installed or skill_installed),
            "mcp_installed": mcp_installed,
            "skill_installed": skill_installed,
            "install_mode": install_mode,
            "config_path": str(cfg_path),
            "skill_path": str(skill_path) if skill_path else None,
        })
    return out


def install_to_agent(
    target_id: str,
    *,
    python_exe: str | None = None,
    plugin_root: Path | str | None = None,
    home: Path | str | None = None,
    isolated_runtime: bool | None = None,
    mode: str = "full",
) -> dict[str, Any]:
    """Install ScholarDeck into one target agent.

    mode:
      - 'full' (default): installs both MCP server configuration and SKILL.md (with embedded CLI fallback).
      - 'cli': installs SKILL.md + Local Runtime Command only (zero MCP config, works immediately without restarting agent).
    """
    tid = (target_id or "").strip().lower()
    if tid not in AGENT_TARGET_BY_ID:
        raise ValueError(f"Unsupported agent target '{target_id}'. Supported: {', '.join(AGENT_TARGET_BY_ID)}")
    eff_mode = (mode or "full").strip().lower()
    if eff_mode not in ("full", "cli"):
        raise ValueError(f"Unsupported install mode '{mode}'. Expected 'full' or 'cli'.")
    spec = AGENT_TARGET_BY_ID[tid]
    h = Path(home).expanduser() if home is not None else Path.home()
    assets_root = resolve_plugin_assets_root(plugin_root)
    entry = build_mcp_server_entry(
        python_exe=python_exe,
        plugin_root=plugin_root,
        isolated_runtime=isolated_runtime,
    )
    cfg_path, skill_path = _resolve_target_paths(spec, h)
    skill_copied = False
    mcp_configured = False

    if eff_mode == "cli":
        # Lightweight zero-MCP mode: strip any prior MCP entry so mode stays cleanly 'cli', then install SKILL.md + CLI runtime
        target_skill = skill_path or (h / ".agents" / "skills" / SERVER_NAME)
        if spec.kind == "plugin_bundle":
            bundle_dir = cfg_path.parent
            bundle_dir.mkdir(parents=True, exist_ok=True)
            for rel in ("plugin.json", "README.md"):
                if (assets_root / rel).is_file():
                    shutil.copy2(assets_root / rel, bundle_dir / rel)
            if (assets_root / "assets").is_dir():
                shutil.copytree(assets_root / "assets", bundle_dir / "assets", dirs_exist_ok=True)
            if cfg_path.is_file():
                cfg_path.unlink(missing_ok=True)
        elif cfg_path.is_file():
            # Cleanly strip prior MCP entry without touching other user servers
            if spec.kind == "toml_codex":
                raw = cfg_path.read_text(encoding="utf-8", errors="replace")
                cleaned = _strip_codex_scholar_deck_toml(raw)
                if cleaned != raw.rstrip():
                    _atomic_write_text(cfg_path, (cleaned + "\n") if cleaned else "")
            else:
                key_name = "servers" if spec.kind == "json_servers" else "mcp" if spec.kind == "json_opencode" else "mcpServers"
                data = _read_json_dict(cfg_path)
                srv = data.get(key_name)
                if isinstance(srv, dict) and SERVER_NAME in srv:
                    srv.pop(SERVER_NAME, None)
                    _atomic_write_text(cfg_path, json.dumps(data, indent=2, ensure_ascii=False) + "\n")
        skill_copied = _copy_skill_tree(assets_root, target_skill, runtime_entry=entry)
        return {
            "target": spec.id,
            "name": spec.name,
            "mode": "cli",
            "installed": True,
            "mcp_configured": False,
            "config_path": str(cfg_path),
            "skill_path": str(target_skill) if skill_copied else None,
            "cli_command": f'"{entry["command"]}" -m scholar_deck.cli',
            "mcp_command": entry["command"],
        }

    if spec.kind == "plugin_bundle":
        bundle_dir = cfg_path.parent
        bundle_dir.mkdir(parents=True, exist_ok=True)
        for rel in ("plugin.json", "README.md"):
            if (assets_root / rel).is_file():
                shutil.copy2(assets_root / rel, bundle_dir / rel)
        if (assets_root / "assets").is_dir():
            shutil.copytree(assets_root / "assets", bundle_dir / "assets", dirs_exist_ok=True)
        if skill_path is not None:
            skill_copied = _copy_skill_tree(assets_root, skill_path, runtime_entry=entry)
        mcp_payload = {"mcpServers": {SERVER_NAME: entry}}
        _atomic_write_text(cfg_path, json.dumps(mcp_payload, indent=2, ensure_ascii=False) + "\n")
        mcp_configured = True

    elif spec.kind == "json_mcpServers":
        data = _read_json_dict(cfg_path)
        servers = data.setdefault("mcpServers", {})
        if not isinstance(servers, dict):
            servers = {}
            data["mcpServers"] = servers
        servers[SERVER_NAME] = entry
        _atomic_write_text(cfg_path, json.dumps(data, indent=2, ensure_ascii=False) + "\n")
        mcp_configured = True
        # Claude Code legacy compatibility: update ~/.claude/mcp.json too only if user already has it
        if spec.id == "claude":
            legacy_mcp = h / ".claude" / "mcp.json"
            if legacy_mcp.is_file():
                ldata = _read_json_dict(legacy_mcp)
                lservers = ldata.setdefault("mcpServers", {})
                if isinstance(lservers, dict):
                    lservers[SERVER_NAME] = entry
                    _atomic_write_text(legacy_mcp, json.dumps(ldata, indent=2, ensure_ascii=False) + "\n")
        if skill_path is not None:
            skill_copied = _copy_skill_tree(assets_root, skill_path, runtime_entry=entry)

    elif spec.kind == "json_servers":
        data = _read_json_dict(cfg_path)
        servers = data.setdefault("servers", {})
        if not isinstance(servers, dict):
            servers = {}
            data["servers"] = servers
        servers[SERVER_NAME] = {"type": "stdio", **entry}
        _atomic_write_text(cfg_path, json.dumps(data, indent=2, ensure_ascii=False) + "\n")
        mcp_configured = True

    elif spec.kind == "json_opencode":
        data = _read_json_dict(cfg_path)
        mcp_map = data.setdefault("mcp", {})
        if not isinstance(mcp_map, dict):
            mcp_map = {}
            data["mcp"] = mcp_map
        oc_entry: dict[str, Any] = {
            "type": "local",
            "command": [str(entry["command"]), *[str(a) for a in (entry.get("args") or [])]],
            "enabled": True,
        }
        if isinstance(entry.get("env"), dict) and entry["env"]:
            oc_entry["environment"] = dict(entry["env"])
        mcp_map[SERVER_NAME] = oc_entry
        _atomic_write_text(cfg_path, json.dumps(data, indent=2, ensure_ascii=False) + "\n")
        mcp_configured = True
        if skill_path is not None:
            skill_copied = _copy_skill_tree(assets_root, skill_path, runtime_entry=entry)

    elif spec.kind == "toml_codex":
        existing = cfg_path.read_text(encoding="utf-8", errors="replace") if cfg_path.is_file() else ""
        cleaned = _strip_codex_scholar_deck_toml(existing)
        section = _format_codex_scholar_deck_toml(entry)
        merged = f"{cleaned}\n\n{section}\n" if cleaned else f"{section}\n"
        _atomic_write_text(cfg_path, merged)
        mcp_configured = True
        if skill_path is not None:
            skill_copied = _copy_skill_tree(assets_root, skill_path, runtime_entry=entry)
        # Codex also discovers skills under ~/.agents/skills/
        _copy_skill_tree(assets_root, h / ".agents" / "skills" / SERVER_NAME, runtime_entry=entry)

    return {
        "target": spec.id,
        "name": spec.name,
        "mode": eff_mode,
        "installed": True,
        "mcp_configured": mcp_configured,
        "config_path": str(cfg_path),
        "skill_path": str(skill_path) if (skill_path and skill_copied) else None,
        "cli_command": f'"{entry["command"]}" -m scholar_deck.cli',
        "mcp_command": entry["command"],
    }


def uninstall_from_agent(
    target_id: str,
    *,
    home: Path | str | None = None,
) -> dict[str, Any]:
    """Remove ScholarDeck MCP entry and installed skill files from one target agent."""
    tid = (target_id or "").strip().lower()
    if tid not in AGENT_TARGET_BY_ID:
        raise ValueError(f"Unsupported agent target '{target_id}'. Supported: {', '.join(AGENT_TARGET_BY_ID)}")
    spec = AGENT_TARGET_BY_ID[tid]
    h = Path(home).expanduser() if home is not None else Path.home()
    cfg_path, skill_path = _resolve_target_paths(spec, h)
    removed = False

    if spec.kind == "plugin_bundle":
        bundle_dir = cfg_path.parent
        if bundle_dir.is_dir():
            shutil.rmtree(bundle_dir, ignore_errors=True)
            removed = True
    elif spec.kind == "json_mcpServers":
        if cfg_path.is_file():
            data = _read_json_dict(cfg_path)
            servers = data.get("mcpServers")
            if isinstance(servers, dict) and SERVER_NAME in servers:
                servers.pop(SERVER_NAME, None)
                _atomic_write_text(cfg_path, json.dumps(data, indent=2, ensure_ascii=False) + "\n")
                removed = True
        if spec.id == "claude":
            legacy_mcp = h / ".claude" / "mcp.json"
            if legacy_mcp.is_file():
                ldata = _read_json_dict(legacy_mcp)
                lservers = ldata.get("mcpServers")
                if isinstance(lservers, dict) and SERVER_NAME in lservers:
                    lservers.pop(SERVER_NAME, None)
                    _atomic_write_text(legacy_mcp, json.dumps(ldata, indent=2, ensure_ascii=False) + "\n")
                    removed = True
    elif spec.kind == "json_servers":
        if cfg_path.is_file():
            data = _read_json_dict(cfg_path)
            servers = data.get("servers")
            if isinstance(servers, dict) and SERVER_NAME in servers:
                servers.pop(SERVER_NAME, None)
                _atomic_write_text(cfg_path, json.dumps(data, indent=2, ensure_ascii=False) + "\n")
                removed = True
    elif spec.kind == "json_opencode":
        if cfg_path.is_file():
            data = _read_json_dict(cfg_path)
            mcp_map = data.get("mcp")
            if isinstance(mcp_map, dict) and SERVER_NAME in mcp_map:
                mcp_map.pop(SERVER_NAME, None)
                _atomic_write_text(cfg_path, json.dumps(data, indent=2, ensure_ascii=False) + "\n")
                removed = True
    elif spec.kind == "toml_codex":
        if cfg_path.is_file():
            raw = cfg_path.read_text(encoding="utf-8", errors="replace")
            cleaned = _strip_codex_scholar_deck_toml(raw)
            if cleaned != raw.rstrip():
                _atomic_write_text(cfg_path, (cleaned + "\n") if cleaned else "")
                removed = True

    if skill_path is not None and skill_path.is_dir():
        shutil.rmtree(skill_path, ignore_errors=True)
        removed = True

    return {
        "target": spec.id,
        "name": spec.name,
        "removed": removed,
        "config_path": str(cfg_path),
    }


def expand_target_selection(
    targets: Iterable[str],
    *,
    home: Path | str | None = None,
) -> list[str]:
    """Expand 'auto' (all detected agents, or antigravity+claude fallback) and 'all' into concrete IDs."""
    raw = [t.strip().lower() for item in targets for t in str(item).split(",") if t.strip()]
    if not raw or "auto" in raw:
        detected = [t["id"] for t in list_agent_targets(home=home) if t["detected"]]
        return detected or ["antigravity", "claude"]
    if "all" in raw:
        return [spec.id for spec in AGENT_TARGETS]
    out: list[str] = []
    for t in raw:
        if t not in AGENT_TARGET_BY_ID:
            raise ValueError(f"Unsupported agent target '{t}'. Supported: auto, all, {', '.join(AGENT_TARGET_BY_ID)}")
        if t not in out:
            out.append(t)
    return out
