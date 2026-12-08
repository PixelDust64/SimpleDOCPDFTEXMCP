"""
Instalador multi-agente para o servidor MCP `docs-pdf-editor` e sua Skill companheira.

Registra de forma não-destrutiva (preservando configurações existentes) em:
- Antigravity (~/.gemini/config/mcp_config.json + ~/.gemini/config/skills/)
- Claude Code (~/.claude.json + ~/.claude/skills/ e/ou .mcp.json de projeto)
- OpenCode (~/.config/opencode/opencode.json + ~/.config/opencode/skills/ e/ou opencode.json de projeto)
- OpenAI Codex (~/.codex/config.toml + ~/.codex/skills/ + ~/.agents/skills/ e/ou .codex/config.toml de projeto)
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
from pathlib import Path
from typing import Any

SERVER_NAME = "docs-pdf-editor"
REPO_ROOT = Path(__file__).resolve().parent
SKILL_SRC = REPO_ROOT / "skills" / SERVER_NAME / "SKILL.md"


def _detect_command() -> tuple[str, list[str]]:
    """Retorna (command, args) apontando para o Python/script do ambiente virtual local."""
    if os.name == "nt":
        venv_py = REPO_ROOT / ".venv" / "Scripts" / "python.exe"
    else:
        venv_py = REPO_ROOT / ".venv" / "bin" / "python"

    py_cmd = str(venv_py if venv_py.exists() else Path(sys.executable).resolve())
    server_script = str((REPO_ROOT / "server.py").resolve())
    return py_cmd, [server_script]


def _read_json_safe(path: Path) -> dict[str, Any]:
    if not path.exists():
        return {}
    raw = path.read_text(encoding="utf-8").strip()
    if not raw:
        return {}
    return json.loads(raw)


def _write_json_atomic(path: Path, data: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    shutil.move(str(tmp), str(path))


def _install_skill(dest_dir: Path) -> Path:
    target = dest_dir / SERVER_NAME / "SKILL.md"
    target.parent.mkdir(parents=True, exist_ok=True)
    if SKILL_SRC.exists():
        shutil.copy2(SKILL_SRC, target)
    return target


def install_antigravity(home: Path, cmd: str, args: list[str]) -> dict[str, str]:
    cfg_path = home / ".gemini" / "config" / "mcp_config.json"
    data = _read_json_safe(cfg_path)
    servers = data.setdefault("mcpServers", {})
    servers[SERVER_NAME] = {
        "command": cmd,
        "args": args,
        "env": {"PYTHONIOENCODING": "utf-8"},
    }
    _write_json_atomic(cfg_path, data)
    skill_path = _install_skill(home / ".gemini" / "config" / "skills")
    return {"mcp_config": str(cfg_path), "skill": str(skill_path)}


def install_claude_code(
    home: Path, cmd: str, args: list[str], project_dir: Path | None = None
) -> dict[str, str]:
    entry = {
        "type": "stdio",
        "command": cmd,
        "args": args,
        "env": {"PYTHONIOENCODING": "utf-8"},
    }
    if project_dir:
        cfg_path = project_dir / ".mcp.json"
        skill_root = project_dir / ".claude" / "skills"
    else:
        cfg_path = home / ".claude.json"
        skill_root = home / ".claude" / "skills"

    data = _read_json_safe(cfg_path)
    servers = data.setdefault("mcpServers", {})
    servers[SERVER_NAME] = entry
    _write_json_atomic(cfg_path, data)
    skill_path = _install_skill(skill_root)
    return {"mcp_config": str(cfg_path), "skill": str(skill_path)}


def install_opencode(
    home: Path, cmd: str, args: list[str], project_dir: Path | None = None
) -> dict[str, str]:
    if project_dir:
        cfg_path = project_dir / "opencode.json"
        skill_root = project_dir / ".opencode" / "skills"
    else:
        oc_dir = home / ".config" / "opencode"
        cfg_path = (
            oc_dir / "opencode.jsonc"
            if (oc_dir / "opencode.jsonc").exists()
            else oc_dir / "opencode.json"
        )
        skill_root = oc_dir / "skills"

    data = _read_json_safe(cfg_path)
    data.setdefault("$schema", "https://opencode.ai/config.json")
    mcp_map = data.setdefault("mcp", {})
    mcp_map[SERVER_NAME] = {
        "type": "local",
        "command": [cmd, *args],
        "enabled": True,
        "environment": {"PYTHONIOENCODING": "utf-8"},
    }
    _write_json_atomic(cfg_path, data)
    skill_path = _install_skill(skill_root)
    return {"mcp_config": str(cfg_path), "skill": str(skill_path)}


def _upsert_codex_toml(toml_path: Path, cmd: str, args: list[str]) -> None:
    toml_path.parent.mkdir(parents=True, exist_ok=True)
    existing = toml_path.read_text(encoding="utf-8") if toml_path.exists() else ""

    # Remove bloco anterior de docs-pdf-editor se existir, preservando todo o resto do TOML
    pattern = re.compile(
        r"(?ms)^\[mcp_servers\." + re.escape(SERVER_NAME) + r"(?:\.env)?\]\r?\n.*?(?=^\[|\Z)"
    )
    cleaned = pattern.sub("", existing).rstrip()

    cmd_escaped = json.dumps(cmd)
    args_escaped = json.dumps(args)
    block = (
        f"[mcp_servers.{SERVER_NAME}]\n"
        f"command = {cmd_escaped}\n"
        f"args = {args_escaped}\n"
        f"enabled = true\n"
        f"startup_timeout_sec = 20\n"
        f"tool_timeout_sec = 120\n\n"
        f"[mcp_servers.{SERVER_NAME}.env]\n"
        f'PYTHONIOENCODING = "utf-8"\n'
    )

    final_toml = (cleaned + "\n\n" + block) if cleaned else block
    toml_path.write_text(final_toml, encoding="utf-8")


def install_codex(
    home: Path, cmd: str, args: list[str], project_dir: Path | None = None
) -> dict[str, str]:
    if project_dir:
        cfg_path = project_dir / ".codex" / "config.toml"
        skill_path = _install_skill(project_dir / ".agents" / "skills")
        return {"mcp_config": str(cfg_path), "skill": str(skill_path)}

    cfg_path = home / ".codex" / "config.toml"
    _upsert_codex_toml(cfg_path, cmd, args)
    skill_codex = _install_skill(home / ".codex" / "skills")
    skill_agents = _install_skill(home / ".agents" / "skills")
    return {
        "mcp_config": str(cfg_path),
        "skill_codex": str(skill_codex),
        "skill_agents": str(skill_agents),
    }


def write_example_templates(cmd: str, args: list[str]) -> Path:
    cfg_dir = REPO_ROOT / "configs"
    cfg_dir.mkdir(parents=True, exist_ok=True)

    # 1. Claude Code (.mcp.json)
    _write_json_atomic(
        cfg_dir / "claude-code.mcp.json",
        {
            "mcpServers": {
                SERVER_NAME: {
                    "type": "stdio",
                    "command": cmd,
                    "args": args,
                    "env": {"PYTHONIOENCODING": "utf-8"},
                }
            }
        },
    )

    # 2. OpenCode (opencode.json)
    _write_json_atomic(
        cfg_dir / "opencode.json",
        {
            "$schema": "https://opencode.ai/config.json",
            "mcp": {
                SERVER_NAME: {
                    "type": "local",
                    "command": [cmd, *args],
                    "enabled": True,
                    "environment": {"PYTHONIOENCODING": "utf-8"},
                }
            },
        },
    )

    # 3. OpenAI Codex (config.toml)
    _upsert_codex_toml(cfg_dir / "codex.config.toml", cmd, args)

    # 4. Antigravity (mcp_config.json)
    _write_json_atomic(
        cfg_dir / "antigravity.mcp_config.json",
        {
            "mcpServers": {
                SERVER_NAME: {
                    "command": cmd,
                    "args": args,
                    "env": {"PYTHONIOENCODING": "utf-8"},
                }
            }
        },
    )
    return cfg_dir


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(
        prog="docs-pdf-editor install",
        description="Register docs-pdf-editor MCP server and Skill in Antigravity, Claude Code, OpenCode, and Codex.",
    )
    parser.add_argument(
        "--target",
        choices=["all", "antigravity", "claude", "opencode", "codex"],
        default="all",
        help="Target agent platform(s) to configure (default: all).",
    )
    parser.add_argument(
        "--project",
        default="",
        help="Optional project directory for project-scoped config (.mcp.json, opencode.json, .codex/config.toml).",
    )
    parser.add_argument(
        "--write-templates",
        action="store_true",
        help="Optionally regenerate configs/ templates with local machine paths.",
    )
    parsed = parser.parse_args(argv)

    home = Path.home()
    proj = Path(parsed.project).expanduser().resolve() if parsed.project else None
    cmd, args = _detect_command()

    report: dict[str, Any] = {"command": cmd, "args": args, "installed": {}}

    targets = (
        ["antigravity", "claude", "opencode", "codex"]
        if parsed.target == "all"
        else [parsed.target]
    )

    for t in targets:
        if t == "antigravity" and not proj:
            report["installed"]["antigravity"] = install_antigravity(home, cmd, args)
        elif t == "claude":
            report["installed"]["claude_code"] = install_claude_code(home, cmd, args, proj)
        elif t == "opencode":
            report["installed"]["opencode"] = install_opencode(home, cmd, args, proj)
        elif t == "codex":
            if proj:
                _upsert_codex_toml(proj / ".codex" / "config.toml", cmd, args)
            report["installed"]["codex"] = install_codex(home, cmd, args, proj)

    if parsed.write_templates:
        report["templates_dir"] = str(write_example_templates(cmd, args))
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
