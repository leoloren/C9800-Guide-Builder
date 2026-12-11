# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
"""Turn a ParseResult plus the engineer's inputs into a parameters workbook for build_guide.py."""
from __future__ import annotations

import re
from datetime import date
from pathlib import Path

import openpyxl

from . import findings as findings_mod

# Site/Document keys whose template defaults are generic (placeholders and policy), kept for every customer
GENERIC_KEYS = {"temp_admin", "temp_password", "lr_admin", "lr_admin_password", "lr_enable_secret", "lr_line_password",
                "lr_source", "ftp_server", "snmp_group", "snmp_user", "snmp_auth_password", "snmp_priv_password",
                "users_per_ap", "service_port_mask", "ap_mgmt_username", "ap_mgmt_password", "ap_mgmt_secret",
                "ipam_process", "change_board", "monitoring_tool", "doc_title", "org_unit"}
KEEP_TABLES = {"Sizing", "Procedure"}
SIX_GHZ_AP = re.compile(r"C9136|CW916|CW917|CW918")


def wlan_purpose(w: dict) -> str:
    akms = [a.strip() for a in w.get("akm", "").split(",") if a.strip()]
    if w.get("wpa") == "none":
        sec = "Open WLAN" + (" with web authentication" if w.get("web_auth") == "Y" else "")
    elif any(a in akms for a in ("dot1x", "ft-dot1x", "dot1x-sha256", "cckm")):
        sec = f"802.1X WLAN ({w['wpa'].upper().replace('+', '/')}-Enterprise)"
    else:
        kinds = "/".join(k for k, keys in (("PSK", ("psk", "ft-psk")), ("SAE", ("sae", "ft-sae"))) if any(a in akms for a in keys))
        sec = f"{kinds or 'Pre-shared key'} WLAN"
        if w.get("web_auth") == "Y":
            sec += " with web portal"
    extras = []
    if w.get("mac_filter_list"):
        extras.append("MAC filtering")
    if w.get("broadcast_ssid") == "N":
        extras.append("hidden SSID")
    bands = w.get("radio_policy", "all")
    if bands != "all":
        extras.append(bands.replace("24ghz", "2.4").replace("ghz", "").replace(", ", "/") + " GHz")
    if w.get("mobility_anchors"):
        extras.append("anchored to " + ", ".join(a.split(":")[0].strip() for a in w["mobility_anchors"].split(",")))
    return sec + (", " + ", ".join(extras) if extras else "")


def software_image(pid: str, version: str) -> str:
    m = re.match(r"(\d+)\.(\d+)\.(\d+)(\w*)", version)
    ver = f"{m.group(1)}.{m.group(2)}.{int(m.group(3)):02d}{m.group(4)}" if m else version
    family = re.match(r"(C9800-(?:L|40|80|CL))", pid)
    family = family.group(1) if family else "C9800"
    return f"{family}-universalk9.{ver}.SPA.bin" if family == "C9800-CL" else f"{family}-universalk9_wlc.{ver}.SPA.bin"


def build_values(result, inputs: dict, running: str) -> tuple[dict, dict, dict]:
    """Document values, Site values and table rows for the workbook."""
    f, site, t = result.facts, dict(result.site), {k: list(v) for k, v in result.tables.items()}
    host = f["hostname"]
    today = date.today().isoformat()
    doc = {
        "customer": inputs["customer"], "customer_short": inputs["customer_short"],
        "doc_subtitle": inputs.get("doc_subtitle") or "Site {{ site.site_code }} – {{ site.wlc_hostname }}",
        "doc_title": inputs.get("doc_title") or "WLAN Cisco Catalyst 9800 WLC Configuration Guide",
        "doc_version": inputs.get("doc_version", "1.0"), "doc_date": today,
        "author": inputs["engineer"], "author_email": inputs["email"],
        "classification": "{{ doc.customer }} Confidential – internal use only",
        "logo_path": "", "nac_system": "the RADIUS service", "tacacs_system": "the TACACS+ service",
        "design_guide_ref": "the {{ doc.customer }} wireless standards",
    }
    country = re.search(r"^(?:wireless|ap) country (\S+)", running, re.M)
    ap_names = f.get("ap_names", [])
    prefix = ap_names[0] if ap_names else ""
    for name in ap_names[1:]:
        while prefix and not name.startswith(prefix):
            prefix = prefix[:-1]
    prefix = prefix[: prefix.rfind("-") + 1] if "-" in prefix else prefix
    six = any(SIX_GHZ_AP.search(m) for m in f.get("ap_models", {})) or bool(re.search(r"^ap dot11 6ghz ", running, re.M))
    site.update({
        "site_code": inputs.get("site_code") or site.get("rf_network") or host,
        "site_name": inputs.get("site_name") or f"{inputs['customer']} – {host}",
        "site_category": "", "country_code": country.group(1) if country else "US",
        "radio_6ghz": "Y" if six else "N", "user_count": "",
        "wlc_model": f.get("model", ""), "wlc_hostname": host,
        "software_version": f.get("version", ""), "software_image": software_image(f.get("pid", ""), f.get("version", "")),
        "guest_cwa": "N", "guest_preauth_acl": "", "guest_preauth_bypass_ips": "", "webauth_virtual_ip": "",
        "guest_webauth_map": "", "guest_portal_ip": "", "guest_login_url": "", "guest_success_url": "",
        "wlc_name_pattern": re.sub(r"\d+$", "{n}", host), "wlc_name_examples": host,
        "ap_name_pattern": (prefix + "{Location}") if prefix else "", "ap_name_examples": ", ".join(ap_names[:3]),
        "ap_name_filter_example": prefix, "tx_power_ap_model": "",
    })
    models = sorted(f.get("ap_models", {}).items(), key=lambda kv: -kv[1])
    t["Hardware"] = [{"type": "WLC", "model": f.get("pid", ""), "description": "Catalyst 9800 Wireless Controller",
                      "use": "Site controller" + (" (HA SSO pair)" if f.get("ha") else " (standalone)"),
                      "max_uplink": "", "poe": "", "accessories": ""}] + \
                    [{"type": "AP", "model": m, "description": "Access point", "use": f"{n} joined"} for m, n in models]
    t["Hardware_Notes"] = [{"note": f"{f.get('ap_count', 0)} APs were joined when the show tech was collected ({f.get('collected', '')})."}]
    t["Software"] = [{"platform": f"Cisco Catalyst {f.get('model', '9800')} Wireless Controller",
                      "software": "IOS-XE " + ".".join(f.get("version", "").split(".")[:2]),
                      "supported_aps": ", ".join(m for m, _ in models)}]
    t["Versions"] = inputs.get("versions") or [{
        "version": doc["doc_version"], "date": today, "author": inputs["engineer"],
        "changes": f"Built configuration of {host} (IOS-XE {f.get('version', '')}) from show tech-support wireless"
                   + (f" collected {f['collected']}" if f.get("collected") else "")}]
    purposes = inputs.get("wlan_purposes", {})
    for w in t.get("WLANs", []):
        w["purpose"] = purposes.get(w["wlan_name"]) or wlan_purpose(w)
    t["Findings"] = findings_mod.generate(result, running)
    return doc, site, t


def write_workbook(path: Path, bg, doc: dict, site: dict, tables: dict) -> None:
    """Create the workbook from the template schema (bg = build_guide module) and fill it."""
    bg.init_workbook(Path(path))
    wb = openpyxl.load_workbook(path)
    for sheet, values in (("Document", doc), ("Site", site)):
        ws = wb[sheet]
        schema = {key: sample for key, sample, _ in bg.SCHEMA[sheet]["rows"]}
        for r in range(2, ws.max_row + 1):
            key = ws.cell(r, 1).value
            if key is None:
                continue
            value = values.get(key, schema.get(key, "") if key in GENERIC_KEYS else "")
            ws.cell(r, 2).value = value
            ws.cell(r, 2).number_format = "@"
    for name, spec in bg.SCHEMA.items():
        if spec["kind"] != "table" or name in KEEP_TABLES and name not in tables:
            continue
        ws = wb[name]
        header = [c.value for c in ws[1]]
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
        for row in tables.get(name, []):
            ws.append([row.get(col, "") for col in header])
            for cell in ws[ws.max_row]:
                cell.number_format = "@"
    wb.save(path)
