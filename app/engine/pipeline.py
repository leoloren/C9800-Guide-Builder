# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
"""Build pipeline: show tech → workbook → guide (Word page numbers + PDF) → fidelity check → secret scan.

Output layout:  <output folder>/<Customer>/<hostname>/
                    parameters_working.xlsx         editable master (Edit workbook / Rebuild)
                    v1.0/ v1.1/ …                    one folder per build: docx, pdf, md, cli/, xlsx snapshot, BUILD_REPORT.txt
"""
from __future__ import annotations

import contextlib
import io
import re
import shutil
import sys
import zipfile
from datetime import date
from pathlib import Path

import openpyxl

TEMPLATE_DIR = Path(__file__).resolve().parents[2]
if str(TEMPLATE_DIR) not in sys.path:
    sys.path.insert(0, str(TEMPLATE_DIR))

import build_guide as bg  # noqa: E402

from . import compare, state, workbook  # noqa: E402
from .parser import Parser  # noqa: E402
from .showtech import secret_tokens  # noqa: E402

WORD_CONTAINER_TMP = Path.home() / "Library" / "Containers" / "com.microsoft.Word" / "Data" / "tmp"
WORD_APP = Path("/Applications/Microsoft Word.app")

class BuildError(Exception):
    pass


# ---------------------------------------------------------------------------------------------- analysis
def analyze(showtech_path: str) -> dict:
    text = Path(showtech_path).read_text(encoding="utf-8", errors="replace")
    parser = Parser(text)
    result = parser.parse()
    f = result.facts
    wlans = [{"wlan_name": w["wlan_name"], "ssid": w["ssid"], "wlan_id": w["wlan_id"],
              "security": bg.wlan_security_summary(dict(w, akm_list=[a.strip() for a in w["akm"].split(",") if a.strip()])),
              "vlan": w["vlan"], "anchors": w["mobility_anchors"], "purpose": workbook.wlan_purpose(w)}
             for w in result.tables["WLANs"]]
    summary = {
        "hostname": f["hostname"], "model": f["pid"], "version": f["version"], "ha": f["ha"],
        "ap_count": f["ap_count"], "ap_models": [f"{n} x {m}" for m, n in f["ap_models"].most_common()],
        "collected": f["collected"], "wlans": wlans, "notes": result.notes,
        "site_code": result.site.get("rf_network") or f["hostname"],
        "extras": [e["title"] for e in result.tables["Extra_Config"]],
        "static_tags": len(result.tables["AP_Static_Tags"]), "filters": len(result.tables["AP_Filters"]),
    }
    return {"parser": parser, "result": result, "text": text, "summary": summary, "path": showtech_path}


def customer_folder(output_root: Path, customer: str, short: str) -> Path:
    """Existing sub-folder named like the customer or its short code, otherwise a new one named after the customer."""
    accounts = output_root
    if accounts.is_dir():
        for child in accounts.iterdir():
            if child.is_dir() and child.name.lower() in {customer.lower(), short.lower()}:
                return child
    return accounts / re.sub(r"[^\w .&-]+", "", customer).strip()


def next_version(project_dir: Path) -> str:
    versions = [tuple(map(int, m.groups())) for p in project_dir.glob("v*.*") if p.is_dir()
                for m in [re.fullmatch(r"v(\d+)\.(\d+)", p.name)] if m]
    if not versions:
        return "1.0"
    major, minor = max(versions)
    return f"{major}.{minor + 1}"


# ---------------------------------------------------------------------------------------------- build
def build_new(session: dict, inputs: dict, log) -> dict:
    """First build of a controller from an analysed show tech."""
    settings = state.load()
    result, parser = session["result"], session["parser"]
    host = result.facts["hostname"]
    project_dir = customer_folder(Path(settings["output_root"]), inputs["customer"], inputs["customer_short"]) / host
    project_dir.mkdir(parents=True, exist_ok=True)
    version = next_version(project_dir)
    inputs = dict(inputs, doc_version=version)
    log(f"Output folder: {project_dir}/v{version}")
    doc, site, tables = workbook.build_values(result, inputs, parser.st.running)
    working = project_dir / "parameters_working.xlsx"
    if working.exists():
        working = project_dir / f"parameters_working_v{version}.xlsx"
    log("Writing the parameters workbook")
    workbook.write_workbook(working, bg, doc, site, tables)
    out = _build_version(project_dir, version, working, session["text"], log)
    state.remember_project(settings, {
        "customer": inputs["customer"], "customer_short": inputs["customer_short"], "hostname": host,
        "folder": str(project_dir), "working": str(working), "showtech": session["path"],
        "latest_version": version, "latest_dir": out["out_dir"]})
    return out


def rebuild(project: dict, engineer: str, log) -> dict:
    """Rebuild a project from its (edited) working workbook into the next version folder."""
    project_dir, working = Path(project["folder"]), Path(project["working"])
    if not working.exists():
        raise BuildError(f"Working workbook not found: {working}")
    version = next_version(project_dir)
    wb = openpyxl.load_workbook(working)
    ws = wb["Document"]
    for r in range(2, ws.max_row + 1):
        key = ws.cell(r, 1).value
        if key == "doc_version":
            ws.cell(r, 2).value = version
        elif key == "doc_date":
            ws.cell(r, 2).value = date.today().isoformat()
    wb["Versions"].append([version, date.today().isoformat(), engineer, "Rebuilt from the edited parameters workbook"])
    wb.save(working)
    log(f"Rebuilding version {version} from {working.name}")
    text = ""
    showtech = Path(project.get("showtech", ""))
    if showtech.is_file():
        text = showtech.read_text(encoding="utf-8", errors="replace")
    else:
        log("Original show tech not found – the fidelity check is skipped")
    out = _build_version(project_dir, version, working, text, log)
    settings = state.load()
    state.remember_project(settings, dict(project, latest_version=version, latest_dir=out["out_dir"]))
    return out


def _build_version(project_dir: Path, version: str, working: Path, showtech_text: str, log) -> dict:
    out_dir = project_dir / f"v{version}"
    out_dir.mkdir(parents=True, exist_ok=False)
    snapshot = out_dir / f"parameters_v{version}.xlsx"
    shutil.copy2(working, snapshot)

    log("Building the guide and CLI files")
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        rc = bg.build(snapshot, out_dir)
    if rc != 0:
        raise BuildError("The workbook did not validate:\n" + buf.getvalue())
    docx = next(p for p in out_dir.glob("*.docx") if not p.name.startswith("~$"))
    report_path = out_dir / "BUILD_REPORT.txt"
    report = report_path.read_text()

    log("Microsoft Word: page numbers and PDF")
    word = word_finalize(docx)
    log(word["message"])

    fidelity = None
    if showtech_text:
        log("Fidelity check against the running config")
        running = Parser(showtech_text).st.running
        cli_files = sorted((out_dir / "cli").glob("*_0[1345]_*.txt"))
        cli_files = [p for p in cli_files if "secondary" not in p.name]
        fidelity = compare.compare(running, "\n".join(p.read_text() for p in cli_files))
        log(compare.format_result(fidelity).splitlines()[0])

    log("Secret scan of all outputs")
    secrets = secret_scan(out_dir, secret_tokens(showtech_text) if showtech_text else set())
    log(f"Secret scan: {len(secrets)} issue(s)")

    placeholders = re.findall(r"^  (\{.+\})$", report.split("Placeholders still to replace")[1].split("\n\n")[0], re.M) \
        if "Placeholders still to replace" in report else []
    warnings = re.findall(r"^  (.+)$", report.split("Warnings")[1], re.M) if "Warnings" in report else []
    findings = _read_findings(snapshot)

    extra = ["", "=" * 72, word["message"]]
    if fidelity:
        extra += [compare.format_result(fidelity)]
    extra += [f"Secret scan: {'PASS – no secrets found in the outputs' if not secrets else 'FAIL'}"] + [f"  {s}" for s in secrets]
    report_path.write_text(report + "\n".join(extra) + "\n")
    return {
        "out_dir": str(out_dir), "version": version, "docx": str(docx),
        "pdf": word.get("pdf", ""), "word_ok": word["ok"], "word_message": word["message"],
        "fidelity": None if fidelity is None else {"ok": fidelity["ok"], "compared": fidelity["compared"],
                                                    "missing": [" >> ".join(filter(None, x)) for x in fidelity["missing"]],
                                                    "added": [" >> ".join(filter(None, x)) for x in fidelity["added"]]},
        "secrets": secrets, "placeholders": placeholders, "warnings": warnings, "findings": findings,
        "files": sorted(str(p.relative_to(out_dir)) for p in out_dir.rglob("*") if p.is_file() and not p.name.startswith("~$")),
    }


def _read_findings(xlsx: Path) -> list[dict]:
    wb = openpyxl.load_workbook(xlsx, read_only=True)
    if "Findings" not in wb.sheetnames:
        return []
    rows = list(wb["Findings"].iter_rows(values_only=True))
    header = rows[0] if rows else []
    return [dict(zip(header, r)) for r in rows[1:] if r and r[0]]


# ---------------------------------------------------------------------------------------------- Word
def word_finalize(docx: Path) -> dict:
    """Let Microsoft Word fill in the contents page numbers and export the PDF (via Word's own container folder)."""
    if not WORD_APP.exists():
        return {"ok": False, "message": "Microsoft Word not found – open the guide in Word, right-click the contents and "
                                        "choose Update Field, then export the PDF."}
    WORD_CONTAINER_TMP.mkdir(parents=True, exist_ok=True)
    tmp_pdf = WORD_CONTAINER_TMP / (docx.stem + ".pdf")
    tmp_pdf.unlink(missing_ok=True)
    ok, message = bg.word_process(docx, tmp_pdf)
    if not ok:
        return {"ok": False, "message": message + " – update the contents in Word and export the PDF manually."}
    pdf = docx.with_suffix(".pdf")
    if tmp_pdf.exists():
        shutil.move(str(tmp_pdf), pdf)
        return {"ok": True, "pdf": str(pdf), "message": message + "."}
    return {"ok": False, "message": "Word updated the contents but the PDF was not created – export it from Word."}


# ---------------------------------------------------------------------------------------------- checks
SECRET_RX = re.compile(r"<removed>|(?:set-key ascii|password|secret|key|server-key) [5-9] (?!\{)\S{6,}")


def _text_of(path: Path) -> str:
    if path.suffix == ".docx":
        with zipfile.ZipFile(path) as z:
            return re.sub(r"<[^>]+>", " ", z.read("word/document.xml").decode("utf-8", "replace"))
    if path.suffix == ".xlsx":
        wb = openpyxl.load_workbook(path, read_only=True)
        return "\n".join(str(c) for ws in wb.worksheets for row in ws.iter_rows(values_only=True) for c in row if c)
    if path.suffix in {".md", ".txt"}:
        return path.read_text(errors="replace")
    return ""


def secret_scan(folder: Path, tokens: set[str]) -> list[str]:
    issues = []
    for p in sorted(folder.rglob("*")):
        if not p.is_file() or p.name.startswith("~$") or p.suffix not in {".docx", ".xlsx", ".md", ".txt"}:
            continue
        text = _text_of(p)
        for m in SECRET_RX.finditer(text):
            issues.append(f"{p.name}: '{m.group(0)[:40]}'")
        for t in tokens:
            if t in text:
                issues.append(f"{p.name}: encrypted secret from the show tech")
    return issues


# ---------------------------------------------------------------------------------------------- sharing
def zip_deliverables(out_dir: str) -> str:
    out = Path(out_dir)
    target = out / f"{out.parent.name}_{out.name}_deliverables.zip"
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for p in sorted(out.rglob("*")):
            if p.is_file() and p != target and "redacted" not in p.parts and not p.name.startswith("~$") and p.suffix != ".zip":
                z.write(p, p.relative_to(out))
    return str(target)


def redacted_copy(out_dir: str, log) -> dict:
    """Rebuild the guide from a redacted copy of the workbook: IPs, hostnames, domains and the customer masked."""
    out = Path(out_dir)
    snapshot = next(out.glob("parameters_v*.xlsx"))
    red_dir = out / "redacted"
    if red_dir.exists():
        shutil.rmtree(red_dir)
    red_dir.mkdir()
    wb = openpyxl.load_workbook(snapshot)
    doc = {ws.cell(r, 1).value: ws.cell(r, 2).value for ws in [wb["Document"]] for r in range(2, ws.max_row + 1)}
    site = {ws.cell(r, 1).value: ws.cell(r, 2).value for ws in [wb["Site"]] for r in range(2, ws.max_row + 1)}
    words = [(site.get("wlc_hostname") or "", "WLC-01"), (doc.get("customer") or "", "Customer"),
             (site.get("site_code") or "", "SITE"), (doc.get("customer_short") or "", "CUST")]
    words = [(w, r) for w, r in words if w and len(w) >= 3]
    prefixes: dict[str, str] = {}

    def mask(value):
        if not isinstance(value, str) or not value:
            return value
        def ip(m):
            a, b, c, d = m.groups()
            if a in {"255", "0"}:
                return m.group(0)
            key = f"{a}.{b}"
            prefixes.setdefault(key, f"10.{len(prefixes) + 1}")
            return f"{prefixes[key]}.{c}.{d}"
        value = re.sub(r"\b(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})\b", ip, value)
        value = re.sub(r"\b[\w-]+(\.[\w-]+)*\.(com|net|org|io|corp|local|int)\b", "example.com", value, flags=re.I)
        for w, r in words:
            value = re.sub(re.escape(w), r, value, flags=re.I)
        return value

    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if ws.title in {"Document", "Site"} and cell.column == 1:
                    continue
                cell.value = mask(cell.value)
    red_wb = red_dir / "parameters_redacted.xlsx"
    wb.save(red_wb)
    log("Building the redacted guide")
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        rc = bg.build(red_wb, red_dir)
    if rc != 0:
        raise BuildError("The redacted workbook did not validate:\n" + buf.getvalue())
    docx = next(red_dir.glob("*.docx"))
    word = word_finalize(docx)
    log(word["message"])
    target = out / f"{out.parent.name}_{out.name}_redacted.zip"
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for p in sorted(red_dir.rglob("*")):
            if p.is_file() and not p.name.startswith("~$"):
                z.write(p, p.relative_to(red_dir))
    leftovers = [w for w, _ in words if w.lower() in _text_of(docx).lower()]
    return {"folder": str(red_dir), "zip": str(target), "word": word["message"],
            "leftovers": leftovers}
