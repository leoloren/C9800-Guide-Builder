# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
"""Findings and recommendations derived from the parsed configuration."""
from __future__ import annotations

import re

LEGACY_AP = re.compile(r"AIR-AP(18|28|38|48)\d\d|AIR-AP1815|AIR-AP1832|AIR-AP1852|AIR-CAP")
SEVERITY_ORDER = {"High": 0, "Medium": 1, "Low": 2, "Info": 3}


def generate(result, running: str) -> list[dict]:
    f, site, t = result.facts, result.site, result.tables
    out = []

    def add(sev, area, finding, rec):
        out.append({"severity": sev, "area": area, "finding": finding, "recommendation": rec})

    if not f.get("ha"):
        peers = re.findall(rf"wireless mobility group member .* group {re.escape(site.get('mobility_group') or '#')}$", running, re.M)
        add("Medium", "Availability",
            "The controller runs standalone (no HA SSO pair)" + (f"; {len(peers)} peer controller(s) share its mobility group" if peers else "") + ".",
            "Confirm the failover design (HA SSO pair or N+1 with primed APs) meets the site's availability requirement.")
    for w in t.get("WLANs", []):
        if w.get("exclusionlist") == "N":
            add("Medium", "Security", f"Client exclusion is disabled on WLAN {w['wlan_name']}.",
                "Enable client exclusion so repeated authentication failures are blocked.")
        if w.get("wpa") == "none" and w.get("web_auth") != "Y":
            add("High", "Security", f"WLAN {w['wlan_name']} is open without web authentication.",
                "Add web authentication or OWE, or restrict the WLAN.")
        elif w.get("wpa") == "none":
            add("Info", "Security", f"WLAN {w['wlan_name']} is open with web authentication.",
                "Consider Enhanced Open (OWE) to encrypt guest traffic.")
        akms = set(a.strip() for a in w.get("akm", "").split(",") if a.strip())
        if w.get("wpa") == "wpa2" and akms & {"psk", "ft-psk"}:
            add("Low", "Security", f"WLAN {w['wlan_name']} uses WPA2-PSK only.",
                "Plan WPA3-SAE (transition mode first) where clients support it.")
        if w.get("wpa") == "wpa2" and "dot1x" in akms and w.get("pmf") == "none":
            add("Low", "Security", f"WLAN {w['wlan_name']} (802.1X) does not use PMF.",
                "Enable PMF (optional) to protect management frames.")
        if "cckm" in akms:
            add("Low", "Roaming", f"WLAN {w['wlan_name']} uses CCKM, a legacy Cisco fast-roaming method.",
                "Move clients to 802.11r (FT) where supported.")
    if site.get("mgmt_vlan_native") == "Y":
        add("Low", "Infrastructure", "The wireless management VLAN is untagged (native) on the uplink trunk.",
            "Tag the management VLAN and use an unused native VLAN, per Cisco C9800 best practice.")
    if site.get("mgmt_via_wireless") == "Y":
        add("Medium", "Management", "Controller management is allowed from wireless clients (mgmt-via-wireless).",
            "Disable management via wireless unless explicitly required.")
    for s in t.get("Site_Tags", []):
        if re.search(r"^telnet$", s.get("extra_cli", ""), re.M):
            add("High", "Management", f"Telnet is enabled on AP join profile {s.get('ap_join_profile')}.",
                "Disable telnet on APs; use SSH only.")
    if re.search(r"^snmp-server community ", running, re.M):
        add("Medium", "Management", "SNMPv1/v2c communities are configured.",
            "Migrate monitoring to SNMPv3 (authPriv) and remove the communities.")
    if re.search(r"^ip http server$", running, re.M):
        add("Low", "Management", "The plain HTTP server is enabled.",
            "Disable 'ip http server' unless web authentication needs it; manage the controller over HTTPS only.")
    uplinks = [u for u in t.get("Uplinks", []) if u["role"] == "member"]
    if len(uplinks) == 1 and not site.get("port_channel"):
        add("Low", "Infrastructure", f"The controller has a single active uplink ({uplinks[0]['interface']}).",
            "Add a second uplink in a port-channel to the redundant core for link redundancy.")
    legacy = {m: n for m, n in f.get("ap_models", {}).items() if LEGACY_AP.search(m)}
    if legacy:
        models = ", ".join(f"{n} x {m}" for m, n in legacy.items())
        add("Medium", "Lifecycle", f"Wave 2 / legacy Aironet APs are joined ({models}).",
            f"Verify these models are supported on any target release beyond {f.get('version', 'the current one')} and plan their refresh.")
    add("Info", "Software", f"The controller runs IOS-XE {f.get('version', '?')}.",
        "Compare with Cisco's current TAC-recommended C9800 release before the next maintenance window.")
    return sorted(out, key=lambda x: SEVERITY_ORDER[x["severity"]])
