# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
"""Read a Cisco C9800 `show tech-support wireless` file: sections, running-config stanzas, secret scrubbing."""
from __future__ import annotations

import re
from dataclasses import dataclass, field

SECTION_RE = re.compile(r"^-{10,} (show [^\n]+?) -{10,}$", re.M)

# Top-level config the guide never reproduces: defaults, platform bookkeeping, Catalyst Center provisioning.
NOT_REPRODUCED = [
    r"Building configuration", r"Current configuration", r"version ", r"boot", r"end$", r"license udi",
    r"control-plane$", r"vlan internal allocation", r"redundancy$", r"vrf definition Mgmt-intf",
    r"telemetry ", r"crypto pki (trustpoint|certificate)", r"service-template ", r"device classifier",
    r"diagnostic bootup", r"interface Vlan1$", r"ap dot11 (24|5)ghz rf-profile (Low|High|Typical)_Client_Density_rf_",
    r"aaa new-model", r"aaa session-id common", r"hostname ", r"enable secret",
]
NOT_REPRODUCED_RE = re.compile("|".join(f"(?:{p})" for p in NOT_REPRODUCED))

# Cisco default objects: skipped while they hold only their description; carried over once modified.
DEFAULT_OBJECT_RE = re.compile(r"wireless profile \S+ default|wireless tag (site|rf|policy) default|wireless aaa policy default-aaa-policy"
                               r"|ap profile default-ap-profile|wireless cts-sxp profile default|wireless fabric control-plane default")


def trivial_default(head: str, children: list[str]) -> bool:
    return bool(DEFAULT_OBJECT_RE.match(head)) and all(
        not c.strip() or c.strip() == "!" or c.strip().startswith("description ") for c in children)

SECRET_PATTERNS = [
    (re.compile(r"(snmp-server community) <removed>"), r"\1 {SNMP Community}"),
    (re.compile(r"(snmp-server host \S+(?: vrf \S+)?(?: (?:informs|traps))?(?: version (?:1|2c))?) <removed>"), r"\1 {SNMP Trap Community}"),
    (re.compile(r"(set-key ascii) \d \S+"), r"\1 0 {PSK}"),
    (re.compile(r"\b(server-key|key) (\d )?(<removed>|\S+)$"), r"\1 {Shared Secret}"),
    (re.compile(r"\b(password|secret) \d (\S+)"), r"\1 0 {Password}"),
    (re.compile(r"<removed>"), "{Secret}"),
]


def scrub(line: str) -> str:
    """Replace secret values (removed, type 5/6/7/8/9 encrypted) with {placeholders}."""
    for rx, repl in SECRET_PATTERNS:
        line = rx.sub(repl, line)
    return line


def secret_tokens(text: str) -> set[str]:
    """Encrypted secret values present in the source, used to prove none leak into outputs."""
    tokens = set()
    for rx in (r"(?:set-key ascii|password|secret|key|server-key) [5-9] (\S{8,})",):
        tokens.update(m for m in re.findall(rx, text) if m != "<removed>")
    return tokens


@dataclass
class Stanza:
    index: int
    head: str
    children: list[str] = field(default_factory=list)
    used: set[int] = field(default_factory=set)  # indexes of children consumed by the parser
    consumed: bool = False                        # head consumed (stanza modeled)

    def child(self, prefix: str) -> str | None:
        for i, c in enumerate(self.children):
            if c.strip().startswith(prefix):
                return c.strip()
        return None

    def take(self, regex: str) -> list[re.Match]:
        """Match children against regex, mark them used, return the matches."""
        out = []
        for i, c in enumerate(self.children):
            if i in self.used:
                continue
            m = re.fullmatch(regex, c.strip())
            if m:
                self.used.add(i)
                out.append(m)
        return out

    def take1(self, regex: str) -> re.Match | None:
        found = self.take(regex)
        return found[0] if found else None

    def leftover(self) -> list[str]:
        return [c for i, c in enumerate(self.children) if i not in self.used and c.strip() and c.strip() != "!"]


class ShowTech:
    def __init__(self, text: str):
        self.text = text
        self.sections: dict[str, str] = {}
        matches = list(SECTION_RE.finditer(text))
        for i, m in enumerate(matches):
            end = matches[i + 1].start() if i + 1 < len(matches) else len(text)
            self.sections.setdefault(m.group(1).strip(), text[m.end():end])
        self.running = self.sections.get("show running-config", "")
        if not self.running:
            raise ValueError("No 'show running-config' section found – is this a show tech-support wireless file?")
        self.stanzas = parse_stanzas(self.running)

    def section(self, command: str) -> str:
        return self.sections.get(command, "")

    def find(self, regex: str) -> list[Stanza]:
        rx = re.compile(regex)
        return [s for s in self.stanzas if rx.match(s.head)]

    def find1(self, regex: str) -> Stanza | None:
        found = self.find(regex)
        return found[0] if found else None


def parse_stanzas(running: str) -> list[Stanza]:
    lines = running.splitlines()
    stanzas: list[Stanza] = []
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        if not line or line.startswith("!") or line.startswith("Building configuration") or line.startswith("Current configuration"):
            i += 1
            continue
        if line.startswith(" ") and stanzas:
            stanzas[-1].children.append(line)
            i += 1
            continue
        if line.startswith("banner "):
            m = re.match(r"(banner \S+) (\^C|\S)(.*)", line)
            delim = m.group(2) if m else "^C"
            body, rest = [], (m.group(3) if m else "")
            if delim in rest:
                body.append(rest.split(delim)[0])
            else:
                body.append(rest)
                i += 1
                while i < len(lines) and delim not in lines[i]:
                    body.append(lines[i])
                    i += 1
                if i < len(lines):
                    body.append(lines[i].split(delim)[0])
            stanzas.append(Stanza(len(stanzas), m.group(1) if m else line, ["\n".join(body).strip("\n")]))
            i += 1
            continue
        stanzas.append(Stanza(len(stanzas), line))
        i += 1
    return stanzas


def expand_vlans(spec: str) -> list[int]:
    out = []
    for part in spec.split(","):
        part = part.strip()
        if re.fullmatch(r"\d+-\d+", part):
            a, b = map(int, part.split("-"))
            out.extend(range(a, b + 1))
        elif part.isdigit():
            out.append(int(part))
    return out
