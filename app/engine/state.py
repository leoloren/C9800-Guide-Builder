# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
"""Settings and recent projects, stored locally in ~/Library/Application Support/C9800 Guide Builder/."""
from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

STATE_DIR = Path.home() / "Library" / "Application Support" / "C9800 Guide Builder"
STATE_FILE = STATE_DIR / "settings.json"


def load() -> dict:
    try:
        data = json.loads(STATE_FILE.read_text())
    except (OSError, ValueError):
        data = {}
    data.setdefault("engineer", "")
    data.setdefault("email", "")
    data.setdefault("output_root", "")  # folder holding one sub-folder per customer; chosen in the app
    data.setdefault("projects", [])
    return data


def save(data: dict) -> None:
    STATE_DIR.mkdir(parents=True, exist_ok=True)
    tmp = STATE_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, indent=2))
    tmp.replace(STATE_FILE)


def remember_project(data: dict, project: dict) -> None:
    """Insert or update a project (keyed by its folder) at the top of the recent list."""
    project = dict(project, updated=datetime.now().strftime("%Y-%m-%d %H:%M"))
    data["projects"] = [project] + [p for p in data["projects"] if p.get("folder") != project["folder"]]
    data["projects"] = data["projects"][:20]
    save(data)
