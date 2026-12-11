#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.11"
# dependencies = ["pywebview>=5.0", "jinja2>=3.1", "openpyxl>=3.1", "pypandoc_binary>=1.13", "python-docx>=1.1"]
# ///
# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
"""C9800 Guide Builder – desktop app (native window, HTML interface).

Turns a Cisco Catalyst 9800 `show tech-support wireless` into the C9800 configuration guide deliverables.
Everything runs locally; no network calls.
"""
from __future__ import annotations

import json
import re
import subprocess
import sys
import threading
import traceback
from pathlib import Path

import webview
from webview.dom import DOMEventHandler

APP_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(APP_DIR))

from engine import pipeline, state  # noqa: E402
from engine.parser import short_code  # noqa: E402

EMAIL_RX = re.compile(r"^[^@\s]+@[^@\s]+\.[A-Za-z]{2,}$")


class Api:
    def __init__(self):
        self._window = None
        self._session = None
        self._job = {"running": False, "log": [], "result": None, "error": None, "kind": None}
        self._lock = threading.Lock()

    # ----------------------------------------------------------------- settings / helpers
    def get_settings(self):
        data = state.load()
        return {"engineer": data["engineer"], "email": data["email"], "output_root": data["output_root"],
                "projects": data["projects"]}

    def suggest_short(self, customer):
        return short_code(customer or "")

    def choose_file(self):
        result = self._window.create_file_dialog(webview.FileDialog.OPEN, allow_multiple=False,
                                                file_types=("Show tech (*.txt;*.log)", "All files (*.*)"))
        return result[0] if result else None

    def choose_output_folder(self):
        result = self._window.create_file_dialog(webview.FileDialog.FOLDER, allow_multiple=False)
        if not result:
            return None
        data = state.load()
        data["output_root"] = result[0]
        state.save(data)
        return result[0]

    def open_path(self, path):
        if path and Path(path).exists():
            subprocess.run(["open", path])
            return True
        return False

    def reveal(self, path):
        if path and Path(path).exists():
            subprocess.run(["open", "-R", path])

    # ----------------------------------------------------------------- analysis
    def analyze(self, path, engineer, email, customer, short):
        problems = []
        if not engineer.strip():
            problems.append("Enter your name.")
        if not EMAIL_RX.match(email.strip()):
            problems.append("Enter a valid work email.")
        if not customer.strip():
            problems.append("Enter the customer name.")
        if not path or not Path(path).is_file():
            problems.append("Drop or choose a show tech-support wireless file.")
        if not state.load()["output_root"] or not Path(state.load()["output_root"]).is_dir():
            problems.append("Choose the output folder (one sub-folder per customer is created inside it).")
        if problems:
            return {"ok": False, "errors": problems}
        data = state.load()
        data.update(engineer=engineer.strip(), email=email.strip())
        state.save(data)
        try:
            self._session = pipeline.analyze(path)
        except Exception as exc:  # unreadable / not a show tech
            return {"ok": False, "errors": [f"Could not read the show tech: {exc}"]}
        summary = dict(self._session["summary"])
        folder = pipeline.customer_folder(Path(data["output_root"]), customer.strip(), short.strip() or short_code(customer))
        project = folder / summary["hostname"]
        summary["output"] = str(project / f"v{pipeline.next_version(project) if project.exists() else '1.0'}")
        summary["site_name"] = f"{customer.strip()} – {summary['hostname']}"
        return {"ok": True, "summary": summary}

    # ----------------------------------------------------------------- jobs
    def _run(self, kind, func):
        with self._lock:
            if self._job["running"]:
                return False
            self._job = {"running": True, "log": [], "result": None, "error": None, "kind": kind}

        def log(msg):
            self._job["log"].append(str(msg))

        def worker():
            try:
                self._job["result"] = func(log)
            except Exception as exc:
                self._job["error"] = str(exc)
                log(traceback.format_exc(limit=3))
            finally:
                self._job["running"] = False
        threading.Thread(target=worker, daemon=True).start()
        return True

    def poll(self):
        return {"running": self._job["running"], "log": self._job["log"][-200:], "result": self._job["result"],
                "error": self._job["error"], "kind": self._job["kind"]}

    def build(self, payload):
        if not self._session:
            return False
        inputs = {
            "engineer": payload["engineer"].strip(), "email": payload["email"].strip(),
            "customer": payload["customer"].strip(), "customer_short": payload["short"].strip() or short_code(payload["customer"]),
            "site_name": payload.get("site_name", "").strip(), "doc_title": payload.get("doc_title", "").strip(),
            "doc_subtitle": payload.get("doc_subtitle", "").strip(),
            "wlan_purposes": {k: v.strip() for k, v in payload.get("purposes", {}).items() if v.strip()},
        }
        session = self._session
        return self._run("build", lambda log: pipeline.build_new(session, inputs, log))

    def rebuild(self, index):
        project = state.load()["projects"][index]
        engineer = state.load()["engineer"]
        return self._run("build", lambda log: pipeline.rebuild(project, engineer, log))

    def redact(self, out_dir):
        return self._run("redact", lambda log: pipeline.redacted_copy(out_dir, log))

    def zip_outputs(self, out_dir):
        return pipeline.zip_deliverables(out_dir)

    def edit_workbook(self, index):
        project = state.load()["projects"][index]
        return self.open_path(project.get("working"))


def bind(window, api):
    def on_drop(event):
        files = event.get("dataTransfer", {}).get("files", [])
        if files:
            path = files[0].get("pywebviewFullPath") or ""
            window.evaluate_js(f"window.onFileDropped({json.dumps(path)})")

    window.dom.document.events.dragover += DOMEventHandler(lambda e: None, True, True)
    window.dom.document.events.drop += DOMEventHandler(on_drop, True, True)


def set_app_name(name):
    try:  # show the app name instead of "Python" in the macOS menu bar
        from Foundation import NSBundle
        info = NSBundle.mainBundle().localizedInfoDictionary() or NSBundle.mainBundle().infoDictionary()
        info["CFBundleName"] = name
    except Exception:
        pass


def main():
    set_app_name("C9800 Guide Builder")
    api = Api()
    window = webview.create_window("C9800 Guide Builder", url=str(APP_DIR / "ui" / "index.html"), js_api=api,
                                   width=1180, height=820, min_size=(980, 680), text_select=True)
    api._window = window
    webview.start(bind, (window, api))


if __name__ == "__main__":
    main()
