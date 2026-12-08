"""
Configuration loader and user customization manager for the Document-Specific Guidelines Engine.

NOTE: All shipped rules in `guidelines_config.yaml` are DEFAULTS ONLY.
Users are explicitly encouraged to customize, override, or delete rules to fit
their personal writing style and project requirements.
"""

from __future__ import annotations

import copy
import json
from pathlib import Path
from typing import Any

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG_PATH = REPO_ROOT / "guidelines_config.yaml"
BACKUP_DEFAULTS_PATH = REPO_ROOT / "guidelines_engine" / "_factory_defaults.yaml"

DEFAULT_ADVISORY = (
    "These are default style guidelines. You are highly encouraged to edit this "
    "configuration to match your personal writing style and specific project needs."
)

PROJECT_OVERRIDE_FILENAMES = (
    ".docs-guidelines.yaml",
    ".docs-guidelines.yml",
    ".docs-guidelines.json",
    "guidelines_config.yaml",
    "guidelines_config.json",
)


def _deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    """Deep-merge user overrides into base config. Setting a key to None deletes it."""
    merged = copy.deepcopy(base)
    for k, v in override.items():
        if v is None:
            merged.pop(k, None)
        elif isinstance(v, dict) and isinstance(merged.get(k), dict):
            merged[k] = _deep_merge(merged[k], v)
        else:
            merged[k] = copy.deepcopy(v)
    return merged


def _read_config_file(path: Path) -> dict[str, Any]:
    raw = path.read_text(encoding="utf-8")
    if path.suffix.lower() == ".json":
        data = json.loads(raw) if raw.strip() else {}
    else:
        data = yaml.safe_load(raw) or {}
    if not isinstance(data, dict):
        raise ValueError(f"Guidelines config at '{path}' must be a YAML/JSON mapping.")
    return data


def _write_config_file(path: Path, data: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() == ".json":
        path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    else:
        header = (
            "# NOTE: These are default style guidelines. You are highly encouraged to edit this\n"
            "# configuration to match your personal writing style and specific project needs.\n\n"
        )
        body = yaml.safe_dump(data, sort_keys=False, allow_unicode=True, width=100)
        path.write_text(header + body, encoding="utf-8")


def ensure_factory_backup() -> None:
    if DEFAULT_CONFIG_PATH.exists() and not BACKUP_DEFAULTS_PATH.exists():
        BACKUP_DEFAULTS_PATH.parent.mkdir(parents=True, exist_ok=True)
        BACKUP_DEFAULTS_PATH.write_text(
            DEFAULT_CONFIG_PATH.read_text(encoding="utf-8"), encoding="utf-8"
        )


def find_project_override(document_path: Path | None) -> Path | None:
    """Walk up from document_path's directory looking for a project-specific override file."""
    if document_path is None:
        return None
    start_dir = document_path if document_path.is_dir() else document_path.parent
    resolved_default = DEFAULT_CONFIG_PATH.resolve()
    for folder in [start_dir, *start_dir.parents]:
        for fname in PROJECT_OVERRIDE_FILENAMES:
            candidate = (folder / fname).resolve()
            if candidate != resolved_default and candidate.exists():
                return candidate
    return None


def load_guidelines_config(
    custom_config_path: str = "",
    document_path: Path | None = None,
) -> tuple[dict[str, Any], list[str]]:
    """
    Load default `guidelines_config.yaml`, then layer any discovered project override
    or explicit `custom_config_path`. Returns `(merged_config, loaded_paths)`.
    """
    ensure_factory_backup()
    loaded_paths: list[str] = []

    if DEFAULT_CONFIG_PATH.exists():
        cfg = _read_config_file(DEFAULT_CONFIG_PATH)
        loaded_paths.append(str(DEFAULT_CONFIG_PATH))
    elif BACKUP_DEFAULTS_PATH.exists():
        cfg = _read_config_file(BACKUP_DEFAULTS_PATH)
        loaded_paths.append(str(BACKUP_DEFAULTS_PATH))
    else:
        cfg = {"advisory_message": DEFAULT_ADVISORY, "global_frequency": {}, "document_types": {}}

    proj_override = find_project_override(document_path)
    if proj_override is not None:
        cfg = _deep_merge(cfg, _read_config_file(proj_override))
        loaded_paths.append(str(proj_override))

    if custom_config_path:
        c_path = Path(custom_config_path).expanduser().resolve()
        if not c_path.exists():
            raise FileNotFoundError(f"Custom guidelines config not found: {c_path}")
        cfg = _deep_merge(cfg, _read_config_file(c_path))
        loaded_paths.append(str(c_path))

    cfg.setdefault("advisory_message", DEFAULT_ADVISORY)
    return cfg, loaded_paths


def customize_guideline_entry(
    key_path: str,
    new_value: Any = None,
    delete: bool = False,
    target_config_path: str = "",
) -> dict[str, Any]:
    """
    Update, add, or delete an entry in `guidelines_config.yaml` (or `target_config_path`)
    using dot-separated path notation, e.g.:
      - 'global_frequency.watched_terms.we.max_per_1000_words' -> 8.0
      - 'document_types.scientific_paper.rules.penalize_first_person' -> False
      - 'document_types.scientific_paper.rules.subjective_scale_terms.huge' (delete=True)
    """
    ensure_factory_backup()
    cfg_file = (
        Path(target_config_path).expanduser().resolve()
        if target_config_path
        else DEFAULT_CONFIG_PATH
    )
    data = _read_config_file(cfg_file) if cfg_file.exists() else {}

    parts = [p for p in key_path.split(".") if p]
    if not parts:
        raise ValueError("Provide a non-empty dot-separated `key_path`.")

    cursor = data
    for part in parts[:-1]:
        if part not in cursor or not isinstance(cursor[part], dict):
            if delete:
                return {
                    "status": "not_found",
                    "key_path": key_path,
                    "config_path": str(cfg_file),
                    "advisory": DEFAULT_ADVISORY,
                }
            cursor[part] = {}
        cursor = cursor[part]

    leaf = parts[-1]
    if delete:
        removed = cursor.pop(leaf, None)
        action_done = "deleted" if removed is not None else "not_found"
    else:
        cursor[leaf] = new_value
        action_done = "updated"

    data.setdefault("advisory_message", DEFAULT_ADVISORY)
    _write_config_file(cfg_file, data)
    return {
        "status": action_done,
        "key_path": key_path,
        "new_value": None if delete else new_value,
        "config_path": str(cfg_file),
        "advisory": DEFAULT_ADVISORY,
    }


def reset_default_guidelines() -> dict[str, str]:
    """Restore `guidelines_config.yaml` from factory defaults."""
    ensure_factory_backup()
    if BACKUP_DEFAULTS_PATH.exists():
        DEFAULT_CONFIG_PATH.write_text(
            BACKUP_DEFAULTS_PATH.read_text(encoding="utf-8"), encoding="utf-8"
        )
    return {
        "status": "reset_to_factory_defaults",
        "config_path": str(DEFAULT_CONFIG_PATH),
        "advisory": DEFAULT_ADVISORY,
    }
