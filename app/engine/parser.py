# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
"""Customer-agnostic parser: show tech-support wireless → C9800 guide workbook values.

Everything the workbook can model is mapped onto its sheets; every other line of the running config is
carried over verbatim (secrets scrubbed) into Extra_Config so the generated CLI stays faithful.
"""
from __future__ import annotations

import ipaddress
import re
from collections import Counter, OrderedDict
from dataclasses import dataclass, field
from datetime import date

from .showtech import NOT_REPRODUCED_RE, ShowTech, Stanza, expand_vlans, scrub, trivial_default

PHYS_IF = re.compile(r"interface ((?:TenGigabit|TwoGigabit|FortyGigabit|TwentyFiveGig|HundredGig|Gigabit)\S*\d+/\d+/\d+)$")
AKM_MAP = {"dot1x-sha256": "dot1x-sha256", "ft dot1x": "ft-dot1x", "cckm": "cckm", "psk": "psk",
           "ft psk": "ft-psk", "sae": "sae", "ft sae": "ft-sae"}
BASIC_MONITORS = {f"{af} flow monitor wireless-avc-basic{'-ipv6' if af == 'ipv6' else ''} {d}"
                  for af in ("ipv4", "ipv6") for d in ("input", "output")}
ASSURANCE_MONITORS = {f"{af} flow monitor avc_{af}_assurance{s} {d}"
                      for af in ("ipv4", "ipv6") for d in ("input", "output") for s in ("", "_dns", "_rtp")}


@dataclass
class ParseResult:
    document: dict = field(default_factory=dict)
    site: dict = field(default_factory=dict)
    tables: dict = field(default_factory=dict)
    facts: dict = field(default_factory=dict)
    notes: list = field(default_factory=list)


def short_code(customer: str) -> str:
    """'Acme Wireless Corp' → 'AWC', 'Example Corp' → 'EC', 'Contoso' → 'CONT'."""
    words = [w for w in re.split(r"[\s&,.-]+", customer) if w and w.lower() not in {"and", "of", "the", "inc", "llc", "ltd"}]
    caps = "".join(c for w in words for c in w if c.isupper())
    if len(caps) >= 2:
        return caps[:6]
    return re.sub(r"[^A-Za-z0-9]", "", customer).upper()[:4] or "CUST"


class Parser:
    def __init__(self, text: str):
        self.st = ShowTech(text)
        self.r = ParseResult()
        self.extras: "OrderedDict[tuple[str, str], list[str]]" = OrderedDict()

    # ------------------------------------------------------------------ helpers
    def consume(self, s: Stanza) -> Stanza:
        s.consumed = True
        s.used.update(range(len(s.children)))
        return s

    def kv(self, key, value):
        self.r.site[key] = value

    # ------------------------------------------------------------------ main
    def parse(self) -> ParseResult:
        self.facts()
        self.globals()
        self.vlans_and_interfaces()
        self.aaa()
        self.lines_and_http()
        self.wlans()
        self.rf()
        self.tags()
        self.ap_assignment()
        self.collect_extras()
        return self.r

    # ------------------------------------------------------------------ facts
    def facts(self):
        st, f = self.st, self.r.facts
        host = st.find1(r"hostname ")
        f["hostname"] = host.head.split(None, 1)[1] if host else "WLC"
        ver = re.search(r"C9800 Software.*?Version ([\w.()]+)", st.section("show version")) or \
            re.search(r"Cisco IOS XE Software, Version (\S+)", st.section("show version"))
        f["version"] = ver.group(1).rstrip(",") if ver else ""
        pid = re.search(r"^license udi pid (\S+)", st.running, re.M) or \
            re.search(r'PID: (C9800\S*)', st.section("show inventory"))
        f["pid"] = pid.group(1) if pid else "C9800"
        f["model"] = re.sub(r"-K9$|-C$|-F$", "", f["pid"]).replace("-K9", "")
        mode = re.search(r"Hardware Mode = (\S+)", st.section("show redundancy"))
        f["ha"] = bool(mode and mode.group(1).lower() == "duplex")
        clock = st.section("show clock").strip().splitlines()
        f["collected"] = clock[-1].strip().lstrip("*") if clock else ""
        aps = re.findall(r"^(\S+)\s+\d+\s+(\S+)\s+[0-9a-f]{4}\.[0-9a-f]{4}\.[0-9a-f]{4}", st.section("show ap summary"), re.M)
        f["ap_names"] = [a[0] for a in aps]
        f["ap_models"] = Counter(a[1] for a in aps)
        f["ap_count"] = len(aps)

    # ------------------------------------------------------------------ global settings
    def globals(self):
        st, f = self.st, self.r.facts
        for rx in (r"hostname ", r"aaa new-model", r"service password-encryption$", r"ip ssh version 2$",
                   r"ip http (server|authentication local|secure-server)$", r"wireless country ",
                   r"wireless management interface "):
            for s in st.find(rx):
                self.consume(s)
        mgmt_if = st.find1(r"wireless management interface Vlan(\d+)")
        f["mgmt_vlan"] = re.search(r"Vlan(\d+)", mgmt_if.head).group(1) if mgmt_if else ""
        for s in st.find(rf"ip tftp source-interface Vlan{f['mgmt_vlan']}$"):
            self.consume(s)

        gw = st.find1(r"ip route 0\.0\.0\.0 0\.0\.0\.0 (\d+\.\d+\.\d+\.\d+)$") or st.find1(r"ip default-gateway ")
        self.kv("wlc_mgmt_gateway", gw.head.split()[-1] if gw else "")
        if gw:
            self.consume(gw)
        for s in st.find(r"ip default-gateway "):
            self.consume(s)

        def single(regex, key, group=1):
            s = st.find1(regex)
            if s:
                self.consume(s)
                self.kv(key, re.match(regex, s.head).group(group))
            else:
                self.kv(key, "")

        single(r"vtp mode (\S+)", "vtp_mode")
        single(r"vtp domain (\S+)", "vtp_domain")
        single(r"ip domain[ -]name (\S+)$", "domain_name")
        dns = [s for s in st.find(r"ip name-server (?!vrf)") if s]
        self.kv("dns_servers", ", ".join(ip for s in dns for ip in s.head.split()[2:]))
        for s in dns:
            self.consume(s)
        tz = st.find1(r"clock timezone (\S+) (.+)$")
        self.kv("timezone_name", tz.head.split()[2] if tz else "")
        self.kv("timezone_offset", " ".join(tz.head.split()[3:]) if tz else "")
        if tz:
            self.consume(tz)
        single(r"clock summer-time (.+)$", "summer_time")
        single(r"ntp source (\S+)$", "ntp_source")
        ntp = st.find(r"ntp server (?!vrf)(\S+)( prefer)?$")
        self.r.tables["NTP"] = [{"server": s.head.split()[2], "prefer": "Y" if s.head.endswith(" prefer") else "N"}
                                for s in map(self.consume, ntp)]
        acl_line = st.find1(r"ntp access-group peer (\S+)$")
        self.kv("ntp_acl", "")
        self.kv("ntp_acl_entries", "")
        if acl_line:
            num = acl_line.head.split()[-1]
            acl = st.find1(rf"ip access-list standard {re.escape(num)}$")
            entries = []
            ok = acl is not None
            for c in (acl.children if acl else []):
                c = c.strip()
                if re.fullmatch(r"\d+ remark .*", c) or re.fullmatch(r"(\d+ )?deny any", c):
                    continue
                m = re.fullmatch(r"(?:\d+ )?permit (?:host )?(\d+\.\d+\.\d+\.\d+)", c)
                if m:
                    entries.append(m.group(1))
                else:
                    ok = False
            if ok and entries:
                self.consume(acl_line)
                self.consume(acl)
                self.kv("ntp_acl", num)
                self.kv("ntp_acl_entries", ", ".join(entries))

        single(r"wireless mobility group name (\S+)$", "mobility_group")
        single(r"wireless mobility mac-address (\S+)$", "mobility_mac")
        single(r"wireless rf-network (\S+)$", "rf_network")
        via = st.find1(r"wireless mgmt-via-wireless$")
        self.kv("mgmt_via_wireless", "Y" if via else "N")
        if via:
            self.consume(via)
        nc = st.find1(r"netconf-yang$")
        self.kv("netconf", "Y" if nc else "N")
        if nc:
            self.consume(nc)
            for s in st.find(r"netconf-yang ssh port 830$"):
                self.consume(s)
        banner = st.find1(r"banner login$")
        text = banner.children[0] if banner else ""
        self.kv("login_banner", text)
        self.kv("banner_delimiter", next((d for d in "$#%@~|" if d not in text), "$"))
        if banner:
            self.consume(banner)
        fra_i = st.find1(r"ap fra interval (\d+)$")
        fra_s = st.find1(r"ap fra sensitivity (\S+)$")
        self.kv("fra_interval", fra_i.head.split()[-1] if fra_i else "")
        self.kv("fra_sensitivity", fra_s.head.split()[-1] if fra_s else "")
        for s in (fra_i, fra_s):
            if s:
                self.consume(s)
        self.kv("snmp_v3", "N")
        self.kv("snmp_write", "N")

        # HA (best effort; only standalone controllers have been validated)
        self.kv("wlc_ha_enabled", "Y" if f["ha"] else "N")
        self.kv("wlc_ha_hostname", f"{f['hostname']}-HA" if f["ha"] else "")
        rmi = st.find1(r"redun-management interface Vlan\d+ chassis 1 address (\S+) chassis 2 address (\S+)")
        self.kv("rmi_primary_ip", rmi and re.search(r"chassis 1 address (\S+)", rmi.head).group(1) or "")
        self.kv("rmi_secondary_ip", rmi and re.search(r"chassis 2 address (\S+)", rmi.head).group(1) or "")
        if f["ha"] and rmi:
            self.consume(rmi)
            for s in st.find(r"management gateway-failover enable$"):
                self.consume(s)
        self.kv("wlc_ha_mgmt_ip", "")

    # ------------------------------------------------------------------ VLANs, SVIs, uplinks
    def vlans_and_interfaces(self):
        st, f = self.st, self.r.facts
        vlans: "OrderedDict[str, dict]" = OrderedDict()
        for s in st.find(r"vlan \d+$"):
            vid = s.head.split()[1]
            name = s.take1(r"name (\S+)")
            vlans[vid] = {"vlan_id": vid, "name": name.group(1) if name else "", "svi": "N", "on_trunk": "N"}
            s.consumed = True
        for s in st.find(r"interface Vlan(\d+)$"):
            vid = s.head[len("interface Vlan"):]
            if vid == "1" and not s.child("ip address"):
                continue  # default VLAN 1 SVI
            v = vlans.setdefault(vid, {"vlan_id": vid, "name": "", "svi": "N", "on_trunk": "N"})
            ip = s.take1(r"ip address (\S+) (\S+)")
            desc = s.take1(r"description (.+)")
            helpers = [m.group(1) for m in s.take(r"ip helper-address (\S+)")]
            s.take(r"no shutdown")
            v.update({"svi": "Y" if ip else "N", "svi_ip": ip.group(1) if ip else "", "svi_mask": ip.group(2) if ip else "",
                      "description": desc.group(1) if desc else "", "helpers": ", ".join(helpers)})
            s.consumed = True

        mgmt = vlans.get(f["mgmt_vlan"], {})
        self.kv("wlc_mgmt_ip", mgmt.get("svi_ip", ""))
        self.kv("wlc_mgmt_mask", mgmt.get("svi_mask", ""))
        if not f["mgmt_vlan"] or not mgmt.get("svi_ip"):
            self.r.notes.append("Wireless management interface or its IP address was not found")

        # Service port
        gi0 = st.find1(r"interface GigabitEthernet0$")
        sp = gi0.take1(r"ip address (\S+) (\S+)") if gi0 else None
        self.kv("service_port_ip", sp.group(1) if sp else "")
        self.kv("service_port_mask", sp.group(2) if sp else "")
        self.kv("service_port_ip_secondary", "")
        if gi0:
            gi0.take(r"vrf forwarding Mgmt-intf|negotiation auto|no ip address|shutdown")
            gi0.consumed = True

        # Port-channel and physical uplinks
        pcs = st.find(r"interface Port-channel(\d+)$")
        pc = pcs[0] if pcs else None
        self.kv("port_channel", pc.head[len("interface Port-channel"):] if pc else "")
        self.kv("port_channel_description", "")
        self.kv("channel_group_mode", "on")
        trunk_sets, native = [], ""
        if pc:
            d = pc.take1(r"description (.+)")
            self.kv("port_channel_description", d.group(1) if d else "")
            pc.take(r"switchport mode trunk")
            n = pc.take1(r"switchport trunk native vlan (\d+)")
            native = n.group(1) if n else native
            for m in pc.take(r"switchport trunk allowed vlan (?:add )?(\S+)"):
                trunk_sets.append(expand_vlans(m.group(1)))
            pc.consumed = True
        uplinks = []
        for s in st.stanzas:
            m = PHYS_IF.match(s.head)
            if not m:
                continue
            kids = [c.strip() for c in s.children]
            if "shutdown" in kids:
                s.take(r"shutdown|no negotiation auto|negotiation auto")
                uplinks.append({"interface": m.group(1), "role": "shutdown", "description": ""})
                s.consumed = True
            elif "switchport mode trunk" in kids or any(k.startswith("channel-group") for k in kids):
                d = s.take1(r"description (.+)")
                s.take(r"switchport mode trunk|negotiation auto|cdp enable")
                n = s.take1(r"switchport trunk native vlan (\d+)")
                native = n.group(1) if n else native
                if not pc:
                    for mm in s.take(r"switchport trunk allowed vlan (?:add )?(\S+)"):
                        trunk_sets.append(expand_vlans(mm.group(1)))
                else:
                    s.take(r"switchport trunk allowed vlan (?:add )?\S+")
                cg = s.take1(r"channel-group \d+ mode (\S+)")
                if cg:
                    self.kv("channel_group_mode", cg.group(1))
                uplinks.append({"interface": m.group(1), "role": "member", "description": d.group(1) if d else ""})
                s.consumed = True
        self.r.tables["Uplinks"] = uplinks
        self.kv("mgmt_vlan_native", "Y" if native and native == f["mgmt_vlan"] else "N")
        allowed = set().union(*map(set, trunk_sets)) if trunk_sets else set()
        if not trunk_sets:
            self.r.notes.append("No 'switchport trunk allowed vlan' found on the uplink – the guide restricts the trunk to the configured VLANs")
        rows = []
        for vid, v in vlans.items():
            role = "management" if vid == f["mgmt_vlan"] else "client"
            v["on_trunk"] = "Y" if (int(vid) in allowed or not trunk_sets) else "N"
            if role == "management":
                v["on_trunk"] = "Y"
            rows.append(dict(v, role=role, purpose="WLAN management" if role == "management" else "",
                             ipam_name="", vrf="", user_multiplier=""))
        rows.sort(key=lambda r: r["role"] != "management")
        self.r.tables["VLANs"] = rows
        f["vlan_names"] = {v["name"] for v in rows if v["name"]} | {v["vlan_id"] for v in rows}

    # ------------------------------------------------------------------ AAA
    def aaa(self):
        st = self.st
        radius = []
        for s in st.find(r"radius server (\S+)$"):
            a = s.take1(r"address ipv4 (\S+)(?: auth-port (\d+))?(?: acct-port (\d+))?")
            if not a:
                continue
            t = s.take1(r"timeout (\d+)")
            rt = s.take1(r"retransmit (\d+)")
            s.take(r"key .*")
            radius.append({"name": s.head.split()[2], "ip": a.group(1), "auth_port": a.group(2) or "1812",
                           "acct_port": a.group(3) or "1813", "timeout": t.group(1) if t else "",
                           "retransmit": rt.group(1) if rt else "", "key": "{RADIUS Shared Secret}", "coa": "N"})
            s.consumed = True
        self.r.tables["RADIUS_Servers"] = radius
        groups_r, groups_t = [], []
        for s in st.find(r"aaa group server (radius|tacacs\+) (\S+)$"):
            servers = [m.group(1) for m in s.take(r"server name (\S+)")]
            row = {"name": s.head.split()[-1], "servers": ", ".join(servers)}
            if "radius" in s.head:
                dt = s.take1(r"deadtime (\d+)")
                row["deadtime"] = dt.group(1) if dt else ""
                groups_r.append(row)
            else:
                groups_t.append(row)
            s.consumed = True
        self.r.tables["RADIUS_Groups"] = groups_r
        self.r.tables["TACACS_Groups"] = groups_t
        coa = []
        da = st.find1(r"aaa server radius dynamic-author$")
        if da:
            for m in da.take(r"client (\S+)( server-key .*)?"):
                coa.append({"ip": m.group(1), "key": "{CoA Shared Secret}" if m.group(2) else ""})
            da.consumed = True
        self.r.tables["RADIUS_CoA_Clients"] = coa
        tacacs = []
        for s in st.find(r"tacacs server (\S+)$"):
            a = s.take1(r"address ipv4 (\S+)")
            if not a:
                continue
            s.take(r"key .*")
            t = s.take1(r"timeout (\d+)")
            tacacs.append({"name": s.head.split()[2], "ip": a.group(1), "key": "{TACACS Shared Secret}",
                           "timeout": t.group(1) if t else ""})
            s.consumed = True
        self.r.tables["TACACS_Servers"] = tacacs

        radius_groups = {g["name"] for g in groups_r}
        rows = []
        for s in st.find(r"aaa (authentication|authorization|accounting) "):
            line = s.head.strip()
            groups = set(re.findall(r"\bgroup (\S+)", line))
            if groups & radius_groups or "group radius" in line or re.match(r"aaa (authentication dot1x|authorization network|accounting (identity|network|update))", line):
                stage = "radius"
            elif re.search(r" default( |$)", line) or re.match(r"aaa authorization (console|config-commands)$", line):
                stage = "final"
            else:
                stage = "tacacs"
            rows.append({"stage": stage, "line": line})
            self.consume(s)
        self.r.tables["AAA_Method_Lists"] = rows
        self.kv("aaa_policy", "")

    # ------------------------------------------------------------------ lines and HTTP admin access
    def lines_and_http(self):
        st = self.st
        con = st.find1(r"line con 0$")
        vtys = st.find(r"line vty (\d+) (\d+)$")
        acl = ""

        def line_lists(s: Stanza, prefix: str):
            if not s:
                for k in ("login_list", "exec_list", "cmd_authz_list", "acct_exec_list"):
                    self.kv(f"{prefix}_{k}", "")
                return
            login = s.take1(r"login authentication (\S+)")
            exe = s.take1(r"authorization exec (\S+)")
            c1 = s.take1(r"authorization commands 1 (\S+)")
            c15 = s.take1(r"authorization commands 15 (\S+)")
            acct = s.take1(r"accounting exec (\S+)")
            self.kv(f"{prefix}_login_list", login.group(1) if login else "")
            self.kv(f"{prefix}_exec_list", exe.group(1) if exe else "")
            same = c1 and c15 and c1.group(1) == c15.group(1)
            self.kv(f"{prefix}_cmd_authz_list", c1.group(1) if same else "")
            if not same:  # put back: emitted from leftovers
                s.used -= {i for i, c in enumerate(s.children) if c.strip().startswith("authorization commands")}
            self.kv(f"{prefix}_acct_exec_list", acct.group(1) if acct else "")

        line_lists(con, "con")
        sess = con.take1(r"session-timeout (\d+)") if con else None
        resp = con.take1(r"timeout login response (\d+)") if con else None
        if con:
            con.take(r"stopbits 1")
            con.consumed = True
        vty = vtys[0] if vtys else None
        line_lists(vty, "vty")
        self.kv("vty_last", str(max(int(s.head.split()[3]) for s in vtys)) if vtys else "15")
        for s in vtys:
            if s is not vty:  # other vty ranges must match the first one to be merged
                if sorted(c.strip() for c in s.children) == sorted(c.strip() for c in vty.children):
                    self.consume(s)
            else:
                s.consumed = True
        if vty:
            vs = vty.take1(r"session-timeout (\d+)")
            vr = vty.take1(r"timeout login response (\d+)")
            sess, resp = sess or vs, resp or vr
            vty.take(r"transport input ssh")
            ac = vty.take1(r"access-class (\S+) in")
            acl = ac.group(1) if ac else ""
        self.kv("line_session_timeout", sess.group(1) if sess else "")
        self.kv("line_login_timeout", resp.group(1) if resp else "")

        # Admin ACL (standard ACL used by VTY access-class)
        rows = []
        acl_stanza = st.find1(rf"ip access-list standard {re.escape(acl)}$") if acl else None
        if acl and not acl_stanza:
            vty.used -= {i for i, c in enumerate(vty.children) if c.strip().startswith("access-class")}
            acl = ""
        if acl_stanza:
            ok = True
            for c in acl_stanza.children:
                c = c.strip()
                if re.fullmatch(r"\d+ remark .*", c) or re.fullmatch(r"(\d+ )?deny any", c):
                    continue
                m = re.fullmatch(r"(?:\d+ )?(permit|deny) (?:host )?(\d+\.\d+\.\d+\.\d+)(?: (\d+\.\d+\.\d+\.\d+))?", c)
                if m:
                    rows.append({"action": m.group(1), "network": m.group(2), "wildcard": m.group(3) or "", "note": ""})
                else:
                    ok = False
            if ok and rows:
                self.consume(acl_stanza)
            else:
                rows, acl = [], ""
                vty.used -= {i for i, c in enumerate(vty.children) if c.strip().startswith("access-class")}
        self.kv("admin_acl", acl if rows else "")
        self.r.tables["Admin_ACL"] = rows
        if rows:
            for s in st.find(rf"ip http access-class ipv4 {re.escape(acl)}$"):
                self.consume(s)

        def http(regex, key):
            s = st.find1(regex)
            self.kv(key, re.match(regex, s.head).group(1) if s else "")
            if s:
                self.consume(s)
        http(r"ip http authentication aaa login-authentication (\S+)$", "http_login_list")
        http(r"ip http authentication aaa exec-authorization (\S+)$", "http_exec_list")
        h1 = st.find1(r"ip http authentication aaa command-authorization 1 (\S+)$")
        h15 = st.find1(r"ip http authentication aaa command-authorization 15 (\S+)$")
        same = h1 and h15 and h1.head.split()[-1] == h15.head.split()[-1]
        self.kv("http_cmd_authz_list", h1.head.split()[-1] if same else "")
        if same:
            self.consume(h1)
            self.consume(h15)
        http(r"ip http timeout-policy (.+)$", "http_timeout_policy")

    # ------------------------------------------------------------------ WLANs and policy profiles
    def wlans(self):
        st = self.st
        tag_pairs = []
        for s in st.find(r"wireless tag policy (\S+)$"):
            for c in s.children:
                m = re.fullmatch(r"wlan (\S+) policy (\S+)", c.strip())
                if m:
                    tag_pairs.append(m.groups())
        policy_for = {}
        for w, p in tag_pairs:
            policy_for.setdefault(w, p)
        self.multi_policy = {w for w, p in tag_pairs if policy_for[w] != p}
        for w in self.multi_policy:
            self.r.notes.append(f"WLAN {w} uses different policy profiles in different policy tags – only the first is modeled")
        policies = {s.head.split()[3]: s for s in st.find(r"wireless profile policy (\S+)$")}
        rows = []
        for s in st.find(r"wlan (\S+) (\d+) (\S+)$"):
            name, wid, ssid = s.head.split()[1:4]
            if name not in policy_for or policy_for[name] not in policies:
                continue  # untagged WLAN → carried over verbatim
            row = self.wlan_row(s, name, wid, ssid)
            row.update(self.policy_row(policies[policy_for[name]]))
            row["policy_profile"] = policy_for[name]
            rows.append(row)
        rows.sort(key=lambda r: int(r["wlan_id"]))
        self.r.tables["WLANs"] = rows

    def wlan_row(self, s: Stanza, name, wid, ssid) -> dict:
        kids = {c.strip() for c in s.children}
        row = {"wlan_name": name, "ssid": ssid, "wlan_id": wid}
        row["broadcast_ssid"] = "N" if s.take1(r"no broadcast-ssid") else "Y"
        row["band_select"] = "Y" if s.take1(r"band-select") else "N"
        row["disable_chd"] = "Y" if s.take1(r"no chd") else "N"
        row["client_steering"] = "Y" if s.take1(r"client-steering") else "N"
        row["dot11g_only"] = "Y" if s.take1(r"dot11bg 11g") else "N"
        d24 = re.search(r"^dtim dot11 24ghz (\d+)$", "\n".join(kids), re.M)
        d5 = re.search(r"^dtim dot11 5ghz (\d+)$", "\n".join(kids), re.M)
        row["dtim"] = ""
        if d24 and d5 and d24.group(1) == d5.group(1):
            row["dtim"] = d24.group(1)
            s.take(r"dtim dot11 (24|5)ghz \d+")
        mf = s.take1(r"mac-filtering (\S+)")
        row["mac_filter_list"] = mf.group(1) if mf else ""
        pb = s.take1(r"peer-blocking (\S+)")
        row["peer_blocking"] = pb.group(1) if pb else "none"
        bands = [m.group(1) for m in s.take(r"radio policy dot11 (24ghz|5ghz|6ghz)")]
        row["radio_policy"] = ", ".join(bands) if bands else "all"
        row["ft"] = "on" if s.take1(r"security ft") else ("off" if s.take1(r"no security ft adaptive") else "adaptive")
        open_wlan = "no security wpa" in kids
        if open_wlan:
            s.take(r"no security wpa|no security wpa wpa2|no security wpa wpa2 ciphers aes|no security wpa akm dot1x")
            row.update(wpa="none", akm="", psk="")
        else:
            wpa3 = bool(s.take1(r"security wpa wpa3"))
            no_wpa2 = bool(s.take1(r"no security wpa wpa2"))
            row["wpa"] = "wpa3" if (wpa3 and no_wpa2) else ("wpa2+wpa3" if wpa3 else "wpa2")
            akms = [] if s.take1(r"no security wpa akm dot1x") else ["dot1x"]
            for m in s.take(r"security wpa akm (.+)"):
                akm = AKM_MAP.get(m.group(1))
                if akm and not (akm.startswith("ft-") and row["ft"] != "on"):
                    akms.append(akm)
                else:  # not modeled: put the line back as extra
                    s.used.discard(next(i for i, c in enumerate(s.children) if c.strip() == m.group(0)))
            row["akm"] = ", ".join(akms)
            key = s.take1(r"security wpa psk set-key ascii \d \S+")
            row["psk"] = f"{{{ssid} PSK}}" if key else ""
            if not any(a in akms for a in ("psk", "ft-psk", "sae", "ft-sae")) and key:
                row["akm"] = row["akm"]  # key without PSK/SAE akm: keep placeholder anyway
        auth = s.take1(r"security dot1x authentication-list (\S+)")
        row["auth_list"] = auth.group(1) if auth else ""
        pmf = s.take1(r"security pmf (optional|mandatory)")
        row["pmf"] = pmf.group(1) if pmf else "none"
        wa = s.take1(r"security web-auth(?: parameter-map (\S+))?")
        row["web_auth"] = "Y" if wa else "N"
        row["web_auth_map"] = wa.group(1) or "" if wa else ""
        s.take(r"no shutdown")
        row["wlan_extra_cli"] = "\n".join(scrub(c.strip()) for c in s.leftover() if c.strip() != "shutdown")
        if "shutdown" in kids:
            self.add_extra("end", "Disabled WLANs (as found)", [s.head, " shutdown"])
        s.consumed = True
        s.used.update(range(len(s.children)))
        return row

    def policy_row(self, s: Stanza) -> dict:
        row = {"aaa_override": "Y" if s.take1(r"aaa-override") else "N"}
        ap = s.take1(r"aaa-policy (\S+)")
        row["aaa_policy"] = ap.group(1) if ap else ""
        acct = s.take1(r"accounting-list (\S+)")
        row["accounting_list"] = acct.group(1) if acct else ""
        desc = s.take1(r'description "?(.*?)"?')
        row["policy_description"] = desc.group(1) if desc else ""
        if s.take1(r"no exclusionlist"):
            row.update(exclusionlist="N", exclusion_timeout="")
        else:
            to = s.take1(r"exclusionlist timeout (\d+)")
            row.update(exclusionlist="Y", exclusion_timeout=to.group(1) if to else "")
        it = s.take1(r"idle-timeout (\d+)")
        row["idle_timeout"] = it.group(1) if it else ""
        row["dhcp_required"] = "Y" if s.take1(r"ipv4 dhcp required") else "N"
        monitors = {c.strip() for c in s.children if re.match(r"\s*ipv[46] flow monitor ", c)}
        if monitors == BASIC_MONITORS:
            row["flow_monitors"] = "basic"
            s.take(r"ipv[46] flow monitor .*")
        elif monitors == ASSURANCE_MONITORS:
            row["flow_monitors"] = "assurance"
            s.take(r"ipv[46] flow monitor .*")
        else:
            row["flow_monitors"] = "none"
        row["mobility_anchors"] = ", ".join(f"{m.group(1)}:{m.group(2)}" if m.group(2) else m.group(1)
                                            for m in s.take(r"mobility anchor (\S+)(?: priority (\d+))?"))
        row["nac"] = "Y" if s.take1(r"nac") else "N"
        st_ = s.take1(r"session-timeout (\d+)")
        row["session_timeout"] = st_.group(1) if st_ else ""
        vl = s.take1(r"vlan (\S+)")
        row["vlan"] = vl.group(1) if vl else ""
        spi = s.take1(r"service-policy input (\S+)")
        spo = s.take1(r"service-policy output (\S+)")
        row["service_policy_in"] = spi.group(1) if spi else ""
        row["service_policy_out"] = spo.group(1) if spo else ""
        row["qos_mode"] = "none"
        s.take(r"no shutdown")
        row["policy_extra_cli"] = "\n".join(scrub(c.strip()) for c in s.leftover() if c.strip() != "shutdown")
        s.consumed = True
        s.used.update(range(len(s.children)))
        return row

    # ------------------------------------------------------------------ RF
    def rf(self):
        st = self.st
        profiles = []
        for s in st.find(r"ap dot11 (24ghz|5ghz) rf-profile (\S+)$"):
            if NOT_REPRODUCED_RE.match(s.head):
                continue
            band, name = s.head.split()[2], s.head.split()[4]
            row = {"band": band, "name": name, "density": name}
            row["dca_add_channels"] = ", ".join(m.group(1) for m in s.take(r"channel add (\d+)"))
            row["dca_remove_channels"] = ", ".join(m.group(1) for m in s.take(r"channel remove (\d+)"))
            cw = s.take1(r"channel chan-width (\S+)")
            row["chan_width"] = cw.group(1) if cw else ""
            d = s.take1(r'description "?(.*?)"?')
            row["description"] = d.group(1) if d else ""
            for kind in ("disable", "mandatory", "supported"):
                row[f"rates_{kind}"] = ", ".join(m.group(1).replace("_", ".") for m in s.take(rf"rate RATE_([\d_]+)M {kind}"))
            for key, rx in (("trap_clients", r"trap threshold clients (\d+)"), ("trap_interference", r"trap threshold interference (\d+)"),
                            ("trap_utilization", r"trap threshold utilization (\d+)"), ("tx_power_max", r"tx-power max (-?\d+)"),
                            ("tx_power_min", r"tx-power min (-?\d+)"), ("tpc_threshold", r"tx-power v1 threshold (-?\d+)")):
                m = s.take1(rx)
                row[key] = m.group(1) if m else ""
            s.take(r"no shutdown")
            row["extra_cli"] = "\n".join(scrub(c.strip()) for c in s.leftover() if c.strip() != "shutdown")
            profiles.append(row)
            self.consume(s)
        self.r.tables["RF_Profiles"] = profiles

        rrm = []
        for band in ("5ghz", "24ghz"):
            lines = [s for s in st.find(rf"ap dot11 {band} (?!rf-profile)") if not s.children]
            if not lines:
                continue
            row = {"band": band}
            text = {s.head[len(f'ap dot11 {band} '):]: s for s in lines}
            used = set()

            def grab(rx, key):
                for t, s in text.items():
                    m = re.fullmatch(rx, t)
                    if m and t not in used:
                        used.add(t)
                        row[key] = m.group(1) if m.groups() else "Y"
                        return
                row.setdefault(key, "")
            for key, rx in (("dca_interval", r"rrm channel dca interval (\d+)"), ("dca_sensitivity", r"rrm channel dca sensitivity (\S+)"),
                            ("chan_width", r"rrm channel dca chan-width (\S+)"), ("edca_profile", r"edca-parameters (\S+)"),
                            ("rrm_clients", r"rrm profile clients (\d+)"), ("rrm_foreign", r"rrm profile foreign (\d+)"),
                            ("rrm_utilization", r"rrm profile utilization (\d+)")):
                grab(rx, key)
            row["cleanair_event"] = "Y" if "rrm channel cleanair-event" in text else "N"
            row["tsm"] = "Y" if "tsm" in text else "N"
            used |= {t for t in ("rrm channel cleanair-event", "tsm") if t in text}
            media = {"cac media-stream acm", "media-stream multicast-direct", "media-stream multicast-direct admission-besteffort",
                     "media-stream video-redirect"}
            voice = {"cac voice sip", "cac voice acm"}
            row["media_stream"] = "Y" if media <= set(text) else "N"
            row["voice_cac"] = "Y" if voice <= set(text) else "N"
            used |= (media if row["media_stream"] == "Y" else set()) | (voice if row["voice_cac"] == "Y" else set())
            row["dca_add_channels"] = ", ".join(re.fullmatch(r"rrm channel dca add (\d+)", t).group(1)
                                                for t in text if re.fullmatch(r"rrm channel dca add (\d+)", t))
            used |= {t for t in text if t.startswith("rrm channel dca add ")}
            for kind in ("disable", "mandatory", "supported"):
                rates = [re.fullmatch(rf"rate RATE_([\d_]+)M {kind}", t).group(1).replace("_", ".")
                         for t in text if re.fullmatch(rf"rate RATE_([\d_]+)M {kind}", t)]
                row[f"rates_{kind}"] = ", ".join(rates)
                used |= {t for t in text if re.fullmatch(rf"rate RATE_[\d_]+M {kind}", t)}
            if "shutdown" in text:
                self.add_extra("end", "Disabled radio bands (as found)", [f"ap dot11 {band} shutdown"])
                used.add("shutdown")
            row["extra_cli"] = "\n".join(f"ap dot11 {band} {t}" for t in text if t not in used)
            for s in lines:
                self.consume(s)
            rrm.append(row)
        self.r.tables["RRM_Global"] = rrm

        radios = []
        for s in st.find(r"wireless profile radio (?!default)(\S+)$"):
            ac = s.take1(r"antenna count (\d+)")
            d = s.take1(r'description "?(.*?)"?')
            if ac and not s.leftover():
                radios.append({"name": s.head.split()[3], "antenna_count": ac.group(1), "description": d.group(1) if d else ""})
                s.consumed = True
            else:
                s.used.clear()
        self.r.tables["Radio_Profiles"] = radios

    # ------------------------------------------------------------------ tags
    def tags(self):
        st = self.st
        joins = {}
        for s in st.find(r"ap profile (\S+)$"):
            if s.head == "ap profile default-ap-profile":
                continue  # default profile: skipped if untouched, otherwise carried over verbatim
            joins[s.head.split()[2]] = s
        site_rows, used_joins = [], set()
        for s in st.find(r"wireless tag site (\S+)$"):
            if re.match(r"wireless tag site default", s.head):
                continue  # default tag: skipped if untouched, otherwise carried over verbatim
            ap = s.take1(r"ap-profile (\S+)")
            d = s.take1(r'description "?(.*?)"?')
            row = {"site_tag": s.head.split()[3], "description": d.group(1) if d else "", "ap_join_profile": "",
                   "tag_extra_cli": "\n".join(scrub(c.strip()) for c in s.leftover())}
            s.consumed = True
            s.used.update(range(len(s.children)))
            jp = joins.get(ap.group(1)) if ap else None
            if ap and not jp:  # tag references default-ap-profile or an unknown profile
                row["tag_extra_cli"] = "\n".join(x for x in (f"ap-profile {ap.group(1)}", row["tag_extra_cli"]) if x)
            if jp and jp.head.split()[2] not in used_joins:
                used_joins.add(jp.head.split()[2])
                row.update(self.join_row(jp))
            site_rows.append(row)
        self.r.tables["Site_Tags"] = site_rows

        policy_rows = []
        for s in st.find(r"wireless tag policy (\S+)$"):
            if re.match(r"wireless tag policy default", s.head):
                continue  # default tag: skipped if untouched, otherwise carried over verbatim
            d = s.take1(r'description "?(.*?)"?')
            modeled = {w["wlan_name"]: w["policy_profile"] for w in self.r.tables["WLANs"]}
            wl = []
            for i, c in enumerate(s.children):
                m = re.fullmatch(r"wlan (\S+) policy (\S+)", c.strip())
                if m and modeled.get(m.group(1)) == m.group(2):
                    wl.append(m.group(1))
                    s.used.add(i)  # pairs that were not modeled stay as leftovers
            policy_rows.append({"name": s.head.split()[3], "description": d.group(1) if d else "", "wlans": ", ".join(wl)})
            s.consumed = True
        self.r.tables["Policy_Tags"] = policy_rows

        rf_rows = []
        for s in st.find(r"wireless tag rf (\S+)$"):
            if re.match(r"wireless tag rf default", s.head):
                continue  # default tag: skipped if untouched, otherwise carried over verbatim
            g = lambda rx: (s.take1(rx) or [None, ""])[1]
            row = {"name": s.head.split()[3], "rf_profile_24ghz": g(r"24ghz-rf-policy (\S+)"), "rf_profile_5ghz": g(r"5ghz-rf-policy (\S+)"),
                   "description": g(r'description "?(.*?)"?'), "slot0_radio_profile": g(r"dot11 24ghz slot0 radio-profile (\S+)"),
                   "slot1_radio_profile": g(r"dot11 5ghz slot1 radio-profile (\S+)"), "slot2_radio_profile": g(r"dot11 5ghz slot2 radio-profile (\S+)")}
            row["extra_cli"] = "\n".join(scrub(c.strip()) for c in s.leftover())
            rf_rows.append(row)
            self.consume(s)
        self.r.tables["RF_Tags"] = rf_rows

        locs = []
        for s in st.find(r"ap location name (\S+)$"):
            d = s.take1(r"description (.+)")
            g = lambda rx: (s.take1(rx) or [None, ""])[1]
            locs.append({"name": s.head.split()[3], "description": d.group(1).strip('"') if d else "",
                         "policy_tag": g(r"tag policy (\S+)"), "rf_tag": g(r"tag rf (\S+)"), "site_tag": g(r"tag site (\S+)"),
                         "applies_to": ""})
            s.consumed = True
        self.r.tables["Locations"] = locs

    def join_row(self, s: Stanza) -> dict:
        g = lambda rx: (s.take1(rx) or [None, ""])[1]
        row = {"ap_join_profile": s.head.split()[2], "join_description": g(r'description "?(.*?)"?'),
               "country": g(r"country (\S+)"), "ntp_server": g(r"ntp ip (\S+)"), "syslog_host": g(r"syslog host (\S+)")}
        p = s.take1(r"capwap backup primary (\S+) (\S+)")
        row.update(capwap_primary_name=p.group(1) if p else "", capwap_primary_ip=p.group(2) if p else "")
        p2 = s.take1(r"capwap backup secondary (\S+) (\S+)")
        row.update(capwap_secondary_name=p2.group(1) if p2 else "", capwap_secondary_ip=p2.group(2) if p2 else "")
        row["disable_usb"] = "Y" if s.take1(r"no usb-enable") else "N"
        mu = s.take1(r"mgmtuser username (\S+) password .*")
        row["ap_mgmt_user"] = "Y" if mu else "N"
        if mu and not self.r.site.get("ap_mgmt_username"):
            self.kv("ap_mgmt_username", mu.group(1))
            self.kv("ap_mgmt_password", "{AP Mgmt Password}")
            self.kv("ap_mgmt_secret", "{AP Mgmt Enable Secret}")
        row["extra_cli"] = "\n".join(scrub(c.strip()) for c in s.leftover())
        self.consume(s)
        return row

    def ap_assignment(self):
        st = self.st
        filters = {}
        for s in st.find(r'ap filter name "?([^"]+?)"?$'):
            name = re.match(r'ap filter name "?([^"]+?)"?$', s.head).group(1)
            g = lambda rx: (s.take1(rx) or [None, ""])[1]
            filters[name] = {"name": name, "name_regex": g(r"ap name-regex (\S+)"), "policy_tag": g(r"tag policy (\S+)"),
                             "rf_tag": g(r"tag rf (\S+)"), "site_tag": g(r"tag site (\S+)"), "priority": ""}
            s.consumed = True
        for s in st.find(r'ap filter priority (\d+) filter-name "?([^"]+?)"?$'):
            m = re.match(r'ap filter priority (\d+) filter-name "?([^"]+?)"?$', s.head)
            if m.group(2) in filters:
                filters[m.group(2)]["priority"] = m.group(1)
                self.consume(s)
        self.r.tables["AP_Filters"] = sorted(filters.values(), key=lambda f: int(f["priority"] or 99))
        static = []
        for s in st.find(r"ap ([0-9a-f]{4}\.[0-9a-f]{4}\.[0-9a-f]{4})$"):
            g = lambda rx: (s.take1(rx) or [None, ""])[1]
            static.append({"ap_mac": s.head.split()[1], "policy_tag": g(r"policy-tag (\S+)"), "rf_tag": g(r"rf-tag (\S+)"),
                           "site_tag": g(r"site-tag (\S+)")})
            s.consumed = True
        self.r.tables["AP_Static_Tags"] = static

    # ------------------------------------------------------------------ everything else → Extra_Config
    def add_extra(self, position: str, title: str, lines: list[str]):
        self.extras.setdefault((position, title), []).extend(lines)

    def collect_extras(self):
        families = [
            ("before_wlans", "Access lists", r"(ip|ipv6) (access-list|prefix-list) "),
            ("before_wlans", "Web-auth parameter maps", r"parameter-map "),
            ("before_wlans", "Flow exporters and monitors", r"flow (record|exporter|monitor) "),
            ("before_wlans", "QoS class and policy maps", r"(class-map|policy-map|table-map) "),
            ("before_wlans", "Wireless AAA policies", r"wireless aaa policy "),
            ("before_wlans", "Wireless profiles", r"wireless profile (?!policy )"),
            ("before_wlans", "6 GHz RF profiles", r"ap dot11 6ghz rf-profile "),
            ("before_wlans", "WLANs not assigned to a policy tag", r"wlan "),
            ("before_wlans", "Policy profiles not used by a policy tag", r"wireless profile policy "),
            ("before_wlans", "Modified default objects", r"(wireless tag \S+ default|ap profile default-ap-profile|wireless aaa policy default)"),
            ("after_global", "Mobility group members and settings", r"wireless mobility "),
            ("end", "Uplink and interface settings", r"interface "),
            ("end", "Logging", r"logging "),
            ("end", "SNMP", r"snmp"),
            ("end", "Rogue detection and wireless protection (WPS)", r"wireless wps "),
            ("end", "6 GHz radio settings", r"ap dot11 6ghz "),
            ("end", "Catalyst Center network assurance", r"network-assurance "),
            ("end", "EEM applets", r"event manager "),
            ("end", "Local user accounts", r"username "),
        ]
        reentry = r"(line |aaa |radius server|tacacs server|wireless tag|ap profile|ap location|ap filter|ap [0-9a-f]{4}\.)"
        skipped_dnac = False
        for s in self.st.stanzas:
            if NOT_REPRODUCED_RE.match(s.head):
                skipped_dnac |= bool(re.match(r"telemetry |crypto pki", s.head))
                continue
            if trivial_default(s.head, s.children):
                continue
            if s.consumed and not s.leftover():
                continue
            if s.head.startswith("banner "):
                text = s.children[0] if s.children else ""
                d = next((c for c in "$#%@~|" if c not in text), "$")
                lines = [f"{s.head} {d}", f"{text}{d}"]
                self.add_extra("end", "Banners", lines)
                continue
            lines = [scrub(s.head)] + [scrub(c.rstrip()) for c in (s.leftover() if s.consumed else s.children)
                                       if c.strip() and c.strip() != "!"]
            for position, title, rx in families:
                if re.match(rx, s.head):
                    break
            else:
                position, title = ("end", "Additional settings on configured objects") if re.match(reentry, s.head) \
                    else ("end", "Platform and global settings")
            self.add_extra(position, title, lines)
        if skipped_dnac:
            self.add_extra("end", "Provisioned by Catalyst Center – not reproduced", [
                "! Not reproduced: telemetry subscriptions/transforms and PKI trustpoints with certificates.",
                "! They are pushed again when the controller is provisioned in Catalyst Center."])
        order = {"after_global": 0, "before_wlans": 1, "end": 2}
        self.r.tables["Extra_Config"] = [{"position": p, "title": t, "cli": "\n".join(lines)}
                                         for (p, t), lines in sorted(self.extras.items(), key=lambda kv: order[kv[0][0]])]


def parse_showtech(text: str) -> ParseResult:
    return Parser(text).parse()
