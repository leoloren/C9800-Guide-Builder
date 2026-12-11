# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
"""Fidelity check: compare generated CLI with the running-config, command by command, in both directions.

Normalizations (equivalent or cosmetic, never counted as mismatches):
- ACL sequence numbers, remarks and the explicit final 'deny any'
- trunk VLAN lists ('100-102' vs '100' + 'add 101,102') compared as sets
- split VTY ranges (e.g. 'line vty 0 4' + 'line vty 5 15') merged into one range
- secrets/placeholders, quotes and whitespace
- defaults and staging-only commands the guide adds while building the controller
"""
from __future__ import annotations

import re

from .showtech import NOT_REPRODUCED_RE, expand_vlans, trivial_default

IGNORE_HEADS = re.compile(r"(?:ip route 0\.0\.0\.0 0\.0\.0\.0|ip default-gateway|ip tftp|ip ssh version|"
                          r"ip http (server|authentication local|secure-server)$|wireless management interface|"
                          r"wireless country|service password-encryption$|ap dot11 (24|5|6)ghz shutdown$|no ap dot11 |"
                          r"no ip access-list |no username |username <secret> privilege 15 secret <secret>$|"
                          r"netconf-yang ssh port 830$|interface GigabitEthernet0$|chassis )")
STAGING_CHILDREN = {
    "line vty": {"privilege level 15", "length 0", "password <secret>"},
    "interface": {"no shutdown", "negotiation auto", "cdp enable", "no negotiation auto"},
    "line con": {"stopbits 1"},
    "wlan": {"no security wpa", "no security wpa wpa2", "no security wpa wpa2 ciphers aes", "no security wpa akm dot1x"},
}


def norm(line: str) -> str:
    line = re.sub(r"\{[^{}]+\}", "<secret>", line.strip())
    line = line.replace("<removed>", "<secret>")
    line = re.sub(r"(set-key ascii) \d \S+", r"\1 <secret>", line)
    line = re.sub(r"\b(key|server-key|password|secret) (\d )?\S+", r"\1 <secret>", line)
    line = line.replace('"', "")
    return re.sub(r"\s+", " ", line)


def pairs(text: str, running: bool) -> set[tuple[str, str]]:
    out: set[tuple[str, str]] = set()
    head, children = "", []
    blocks: list[tuple[str, list[str]]] = []
    for raw in text.splitlines():
        s = raw.strip()
        if not s or s.startswith("!") or s in {"configure terminal", "end", "write memory", "y", "exit"} or s.startswith("-----"):
            continue
        if raw.startswith(" "):
            children.append(s)
        else:
            if head:
                blocks.append((head, children))
            head, children = raw.rstrip(), []
    if head:
        blocks.append((head, children))
    vty_last = 0
    for head, kids in blocks:
        if running and (NOT_REPRODUCED_RE.match(head) or trivial_default(head, kids)):
            continue
        m = re.match(r"line vty (\d+) (\d+)$", head)
        if m:
            vty_last = max(vty_last, int(m.group(2)))
    trunks: dict[str, set] = {}
    for head, kids in blocks:
        if NOT_REPRODUCED_RE.match(head) or trivial_default(head, kids):
            continue
        h = norm(head)
        if re.match(r"line vty \d+ \d+$", h):
            h = f"line vty 0 {vty_last}"
        if IGNORE_HEADS.match(h):
            continue
        is_acl = h.startswith(("ip access-list", "ipv6 access-list"))
        out.add((h, ""))
        trunk = set()
        for k in kids:
            c = norm(k)
            if is_acl:
                c = re.sub(r"^\d+ ", "", c)
                if c.startswith("remark ") or c == "deny any":
                    continue
            mt = re.match(r"switchport trunk allowed vlan (?:add )?(\S+)$", c)
            if mt:
                trunk |= set(expand_vlans(mt.group(1)))
                continue
            if any(h.startswith(prefix) and c in kids_ok for prefix, kids_ok in STAGING_CHILDREN.items()):
                continue
            out.add((h, c))
        if trunk:  # the same interface can be configured in several blocks/files
            trunks.setdefault(h, set()).update(trunk)
    for h, trunk in trunks.items():
        out.add((h, "switchport trunk allowed vlan " + ",".join(map(str, sorted(trunk)))))
    return out


def compare(running_config: str, generated: str) -> dict:
    running_config = re.sub(r"banner (\S+) \^C.*?\^C", r"banner \1", running_config, flags=re.S)
    generated = re.sub(r"banner (\S+) (\S)\n.*?\2\n", r"banner \1\n", generated, flags=re.S)
    run, gen = pairs(running_config, True), pairs(generated, False)
    missing = sorted(run - gen)
    added = sorted(gen - run)
    return {"compared": len(run), "generated": len(gen), "missing": missing, "added": added,
            "ok": not missing and not added}


def format_result(result: dict) -> str:
    lines = [f"Fidelity check: {result['compared']} running-config commands compared, "
             f"{len(result['missing'])} missing, {len(result['added'])} added – {'PASS' if result['ok'] else 'FAIL'}"]
    for title, items in (("In the running config but not generated", result["missing"]),
                         ("Generated but not in the running config", result["added"])):
        if items:
            lines.append(f"  {title}:")
            lines += [f"    {h}" + (f"  >>  {c}" if c else "") for h, c in items]
    return "\n".join(lines)
