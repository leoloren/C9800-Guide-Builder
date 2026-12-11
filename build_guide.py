#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.11"
# dependencies = ["jinja2>=3.1", "openpyxl>=3.1", "pypandoc_binary>=1.13", "python-docx>=1.1"]
# ///
# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
"""Cisco Catalyst 9800 WLC configuration guide generator.

Fill in one parameters workbook per customer/site, then generate:
  * a Word configuration guide (.docx, plus a .md copy) with secrets masked as {placeholders}
  * paste-ready CLI files, one per deployment stage

Usage (run from anywhere):
  uv run build_guide.py init  CUSTOMER_SITE.xlsx           create a workbook pre-filled with sample values
  uv run build_guide.py build CUSTOMER_SITE.xlsx [-o DIR]  validate the workbook and generate the outputs
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import ipaddress
import math
import re
import sys
from pathlib import Path

import jinja2
import openpyxl
import pypandoc
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from docx_format import format_docx

HERE = Path(__file__).resolve().parent
TEMPLATES = HERE / "templates"
ASSETS = HERE / "assets"
MAX_NAME = 32  # C9800 truncates policy profile names (and most profile/tag names) beyond this

# ---------------------------------------------------------------------------
# Workbook schema and sample values.
# KV sheets: (key, sample value, help).  Table sheets: columns [(name, help)] + sample rows.
# Column help starting with "Y/N" or "[a|b|c]" becomes an Excel drop-down.
# ---------------------------------------------------------------------------
SCHEMA: dict[str, dict] = {}


def kv(name, about, rows):
    SCHEMA[name] = {"kind": "kv", "about": about, "rows": rows}


def table(name, about, columns, rows):
    rows = [tuple(r) + ("",) * (len(columns) - len(r)) for r in rows]  # optional trailing columns default to blank
    SCHEMA[name] = {"kind": "table", "about": about, "columns": columns, "rows": rows}


kv("Document", "Document metadata and the names of customer systems used in the narrative.", [
    ("customer", "Example Corp", "Customer name used throughout the guide"),
    ("customer_short", "EXC", "Short customer code, used in output file names"),
    ("doc_title", "WLAN Cisco Catalyst 9800 WLC Configuration Guide", "Document title"),
    ("doc_subtitle", "{{ site.site_name }} ({{ site.site_code }})", "Subtitle. Values may reference other parameters with {{ }}"),
    ("org_unit", "Network Engineering – Enterprise Wireless", "Owning team, shown on the cover"),
    ("doc_version", "1.0", "Document version (also used in the output file name)"),
    ("doc_date", "2026-12-10", "Document date"),
    ("author", "Your Name", "Author shown on the cover"),
    ("author_email", "", "Author work email shown on the cover. Blank = none"),
    ("classification", "{{ doc.customer }} Confidential – internal use only. Uncontrolled when printed.", "Confidentiality statement on the cover"),
    ("logo_path", "", "Optional path to a customer logo (PNG/JPG) for the cover. Blank = no logo"),
    ("nac_system", "Cisco ISE", "RADIUS/NAC platform name used in the text (e.g. Cisco ISE, Aruba ClearPass)"),
    ("tacacs_system", "Cisco ISE", "TACACS+ platform name used in the text"),
    ("ipam_process", "IP subnet request", "Customer process name for requesting IP subnets"),
    ("change_board", "CAB", "Change approval board name"),
    ("monitoring_tool", "network monitoring platform", "Monitoring / NMS name used in the text"),
    ("design_guide_ref", "the WLAN Network Design Guide", "Related design document referenced in the Background section"),
])

kv("Site", "Site, controller, addressing, AAA and management parameters. Values in {braces} are placeholders.", [
    ("site_code", "HQ1", "Facility / site code used in names and descriptions"),
    ("site_name", "Headquarters Campus", "Site display name"),
    ("site_category", "Large campus / hub site", "Site category (matches a row in the Sizing sheet)"),
    ("country_code", "US", "Regulatory country code for the controller and APs"),
    ("radio_6ghz", "N", "Y/N – the site has 6 GHz radios (include the 6 GHz band when setting the country code)"),
    ("user_count", "1500", "Expected number of users at the site (drives AP and subnet estimates)"),
    ("users_per_ap", "10", "Planning ratio: users per AP"),
    ("wlc_model", "C9800-40", "Controller model used in the text"),
    ("wlc_hostname", "US-TX-HQ1-WC01", "Primary controller hostname (also the HA pair hostname)"),
    ("wlc_ha_enabled", "Y", "Y/N – deploy an HA SSO pair"),
    ("wlc_ha_hostname", "US-TX-HQ1-WC01HA", "Secondary controller hostname before pairing"),
    ("wlc_mgmt_ip", "198.51.100.10", "Primary controller management IP"),
    ("wlc_mgmt_mask", "255.255.255.0", "Management subnet mask"),
    ("wlc_mgmt_gateway", "198.51.100.1", "Management default gateway"),
    ("wlc_ha_mgmt_ip", "", "Secondary controller management IP. Blank = management IP + 1"),
    ("rmi_primary_ip", "", "Primary redundancy management (RMI) IP. Blank = management IP + 2"),
    ("rmi_secondary_ip", "", "Secondary RMI IP. Blank = management IP + 3"),
    ("service_port_ip", "192.168.1.2", "Service port (GigabitEthernet0) IP on the primary. Blank = leave the service port unconfigured"),
    ("service_port_ip_secondary", "192.168.1.3", "Service port IP on the secondary"),
    ("service_port_mask", "255.255.255.0", "Service port mask"),
    ("port_channel", "1", "Uplink port-channel number. Blank = no port-channel (trunk configured on each uplink)"),
    ("port_channel_description", "US-TX-HQ1-CORE Po1", "Uplink port-channel description"),
    ("channel_group_mode", "on", "[on|active] – port-channel mode (switch side must match)"),
    ("mgmt_vlan_native", "Y", "Y/N – carry the management VLAN untagged (native) on the uplink trunk"),
    ("mgmt_via_wireless", "Y", "Y/N – allow controller management from wireless clients"),
    ("domain_name", "hq1.example.com", "DNS domain name. Blank = none"),
    ("vtp_mode", "transparent", "[transparent|off] – VTP mode"),
    ("vtp_domain", "hq1.example.com", "VTP domain. Blank = none"),
    ("dns_servers", "203.0.113.53, 203.0.113.54", "DNS servers, comma separated"),
    ("timezone_name", "CST", "Time zone abbreviation. Blank = UTC (no clock commands)"),
    ("timezone_offset", "-6 0", "UTC offset as 'hours minutes'"),
    ("summer_time", "CDT recurring", "Summer time setting. Blank = none"),
    ("ntp_acl", "40", "Standard ACL number restricting NTP peers"),
    ("ntp_acl_entries", "", "IPs allowed by the NTP ACL, comma separated. Blank = the NTP server addresses"),
    ("ntp_source", "", "NTP source interface (e.g. Vlan400). Blank = none"),
    ("mobility_group", "HQ1MD", "Mobility group name"),
    ("mobility_mac", "{WLC Chassis 1 MAC Address}", "Mobility MAC (from 'show chassis' on the primary)"),
    ("rf_network", "HQ1RF", "RF group name"),
    ("login_banner", "WARNING TO UNAUTHORIZED USERS: This system is for use by authorized users only. Any individual using this system acknowledges and consents to monitoring, and the company may take formal action against unauthorized users.", "Login banner text"),
    ("banner_delimiter", "$", "Banner delimiter character (must not appear in the banner text)"),
    ("software_version", "{Target IOS-XE version}", "Target IOS-XE release – check Cisco's TAC recommended release for C9800"),
    ("software_image", "{IOS-XE image file}.bin", "Image file name, e.g. C9800-40-universalk9_wlc.<version>.SPA.bin"),
    ("ftp_server", "{FTP Server IP}", "File server used to copy the image"),
    ("temp_admin", "{Temporary Local Admin}", "Temporary local admin user for staging"),
    ("temp_password", "{Temporary Password}", "Temporary password for staging (secret)"),
    ("lr_admin", "{Last Resort Admin}", "Last-resort local admin user"),
    ("lr_admin_password", "{Last Resort Admin Password}", "Last-resort admin password (secret)"),
    ("lr_enable_secret", "{Last Resort Enable Password}", "Last-resort enable secret (secret)"),
    ("lr_line_password", "{Last Resort Line Password}", "Last-resort VTY line password (secret)"),
    ("lr_source", "the customer's privileged-access / password vault process", "Where engineers obtain last-resort credentials"),
    ("admin_acl", "20", "Standard ACL number for admin (VTY/HTTPS) access"),
    ("aaa_policy", "AAA-POLICY-RADIUS", "Custom wireless AAA policy to create (NAS-ID = AP MAC + SSID). Blank = none"),
    ("radius_global_cli", "radius-server attribute wireless accounting mac-delimiter hyphen\n"
                          "radius-server attribute wireless accounting call-station-id macaddress\n"
                          "radius-server attribute wireless accounting callStationIdCase lower\n"
                          "radius-server attribute wireless authentication callStationIdCase lower\n"
                          "radius-server attribute wireless authentication mac-delimiter hyphen\n"
                          "radius-server attribute wireless authentication call-station-id ap-macaddress-ssid\n"
                          "radius-server dead-criteria time 120 tries 8\n"
                          "radius-server retransmit 4\n"
                          "radius-server timeout 30\n"
                          "radius-server deadtime 5\n"
                          "wireless security dot1x eapol-key retries 4\n"
                          "wireless security dot1x identity-request retries 4\n"
                          "no wireless security dot1x max-login-ignore-identity-response\n"
                          "wireless security dot1x request retries 4",
     "Global RADIUS attributes, timers and 802.1X/EAP settings – one command per line"),
    ("con_login_list", "TACACS-AUTHN-LOGIN", "Console: login authentication list applied in the final stage"),
    ("con_exec_list", "TACACS-AUTHZ-EXEC", "Console: exec authorization list"),
    ("con_cmd_authz_list", "", "Console: command authorization list for levels 1 and 15. Blank = none"),
    ("con_acct_exec_list", "TACACS-ACCT-EXEC", "Console: exec accounting list. Blank = none"),
    ("vty_last", "15", "Last VTY line (line vty 0 <n>)"),
    ("vty_login_list", "TACACS-AUTHN-LOGIN", "SSH: login authentication list"),
    ("vty_exec_list", "TACACS-AUTHZ-EXEC", "SSH: exec authorization list"),
    ("vty_cmd_authz_list", "", "SSH: command authorization list for levels 1 and 15. Blank = none"),
    ("vty_acct_exec_list", "TACACS-ACCT-EXEC", "SSH: exec accounting list. Blank = none"),
    ("line_session_timeout", "10", "Console/SSH session timeout (minutes). Blank = default"),
    ("line_login_timeout", "15", "Console/SSH login response timeout (seconds). Blank = default"),
    ("http_login_list", "TACACS-AUTHN-LOGIN", "HTTPS GUI login authentication list"),
    ("http_exec_list", "TACACS-AUTHZ-EXEC", "HTTPS GUI exec authorization list"),
    ("http_cmd_authz_list", "", "HTTPS GUI command authorization list for levels 1 and 15. Blank = none"),
    ("http_timeout_policy", "idle 600 life 600 requests 5", "ip http timeout-policy values. Blank = default"),
    ("guest_cwa", "Y", "Y/N – include the guest CWA redirect ACL and web-auth parameter maps"),
    ("guest_preauth_acl", "GUEST-PREAUTH", "Redirect ACL name (returned by the NAC in the CWA redirect)"),
    ("guest_preauth_bypass_ips", "203.0.113.40, 203.0.113.10", "IPs that must NOT be redirected (portal, NAC VIPs), comma separated"),
    ("webauth_virtual_ip", "192.0.2.1", "Web-auth virtual IP – use a non-routable address"),
    ("guest_webauth_map", "GUEST-WEBAUTH", "Guest web-auth parameter-map name"),
    ("guest_portal_ip", "203.0.113.40", "Guest portal IP"),
    ("guest_login_url", "https://guest.example.com/guest/portal", "Guest portal login URL"),
    ("guest_success_url", "http://www.example.com", "Redirect after successful guest login"),
    ("fra_interval", "8", "Flexible Radio Assignment interval (hours). Blank = default"),
    ("fra_sensitivity", "low", "[low|medium|high] – FRA sensitivity. Blank = default"),
    ("snmp_v3", "Y", "Y/N – configure SNMPv3 (group, user, views, SNMP_Hosts)"),
    ("snmp_group", "{SNMP Group}", "SNMPv3 group"),
    ("snmp_user", "{SNMP Username}", "SNMPv3 user"),
    ("snmp_auth_password", "{SNMP Authentication Password}", "SNMPv3 auth password (secret)"),
    ("snmp_priv_password", "{SNMP Privacy Password}", "SNMPv3 privacy password (secret)"),
    ("snmp_write", "Y", "Y/N – grant SNMP write access"),
    ("netconf", "Y", "Y/N – enable NETCONF/YANG on port 830"),
    ("ap_mgmt_username", "{{ site.lr_admin }}", "AP management (SSH/console) user set in AP join profiles with ap_mgmt_user = Y"),
    ("ap_mgmt_password", "{{ site.lr_admin_password }}", "AP management password (secret)"),
    ("ap_mgmt_secret", "{{ site.lr_enable_secret }}", "AP management enable secret (secret)"),
    ("wlc_name_pattern", "{CountryISO}-{SubregionISO}-{FacilityCode}-WC{ControllerNumber}", "Controller naming standard"),
    ("wlc_name_examples", "US-TX-HQ1-WC01, US-TX-HQ1-WC02, US-CA-BR7-WC01", "Controller name examples"),
    ("ap_name_pattern", "{CountryISO}-{SubregionISO}-{FacilityCode}-WA-{NearestRoom/Location}", "AP naming standard"),
    ("ap_name_examples", "US-TX-HQ1-WA-A1000, US-TX-HQ1-WA-02CAFE-EAST, US-TX-HQ1-WA-05-NE", "AP name examples"),
    ("ap_name_filter_example", "US-TX-HQ1-WA-05", "Example AP-name filter used to select one floor in the GUI"),
    ("tx_power_ap_model", "C9130AXI", "AP model shown in the TX power table"),
])

table("Versions", "Document revision history (one row per version).",
      [("version", "Version"), ("date", "Date"), ("author", "Author"), ("changes", "Summary of changes")],
      [("1.0", "2026-12-10", "Your Name", "Initial release generated from the C9800 guide template")])

table("Hardware", "Hardware standard table.",
      [("type", "WLC or AP"), ("model", "Orderable model"), ("description", "Hardware description"), ("use", "Where it is used"),
       ("max_uplink", "Uplink capacity"), ("poe", "PoE requirement"), ("accessories", "Required accessories")],
      [("WLC", "C9800-40-K9", "Catalyst 9800-40 Wireless Controller (40 Gbps)", "Large campus / hub site", "4 x 10GbE", "", "C9800-AC-750W power supply"),
       ("WLC", "C9800-L-F-K9", "Catalyst 9800-L Fiber Uplink Wireless Controller (5 Gbps)", "Small site / branch (< 50 APs)", "2 x 10GbE", "", "C9800-RMNT rack mount"),
       ("WLC", "C9800-80-K9", "Catalyst 9800-80 Wireless Controller (80 Gbps)", "Large hub site (> 1000 APs)", "8 x 10GbE", "", "C9800-AC-1100W power supply"),
       ("AP", "C9130AXI-x", "Catalyst 9130AXI Access Point", "Standard indoor AP", "5GbE", "802.3bt UPOE 30.5W", ""),
       ("AP", "C9130AXE-x", "Catalyst 9130AXE Access Point, external antenna", "Indoor AP for challenging RF areas", "5GbE", "802.3bt UPOE 30.5W", "AIR-CAB-002-D8-R antenna adapter"),
       ("AP", "C9124AXD-x", "Catalyst 9124AX, internal directional antenna", "Standard outdoor AP", "2.5GbE", "802.3bt UPOE 30.5W", ""),
       ("AP", "C9124AXI-x", "Catalyst 9124AX, internal omnidirectional antenna", "Standard outdoor AP", "2.5GbE", "802.3bt UPOE 30.5W", ""),
       ("AP", "C9124AXE-x", "Catalyst 9124AX, external antenna", "Outdoor AP for challenging areas", "2.5GbE", "802.3bt UPOE 30.5W", "")])

table("Hardware_Notes", "Bullet notes shown under the hardware/software standard tables.",
      [("note", "Note text")],
      [("Check the regulatory domain code (-x) of each AP for the country of deployment.",),
       ("AP mounts and external antennas must be validated by an RF engineer against the RF design.",)])

table("Software", "Software standard table (the target version comes from Site > software_version).",
      [("platform", "Platform"), ("software", "Software train"), ("supported_aps", "Supported AP families")],
      [("Cisco Catalyst 9800 Series Wireless Controllers", "IOS-XE", "9130, 9124, 9120 (check the release notes for the target version)")])

table("Legacy", "Optional legacy platform end-of-life table. Delete all rows to drop the section.",
      [("model", "Legacy model"), ("software", "Software"), ("eol_announced", "End-of-life announced"), ("last_date_of_support", "Last date of support")],
      [("Cisco 5520", "AireOS", "1/31/2021", "1/31/2027"),
       ("Cisco 3504", "AireOS", "3/31/2021", "1/31/2027"),
       ("Cisco 5508", "AireOS", "1/31/2018", "7/31/2023"),
       ("Cisco 2504", "AireOS", "4/18/2018", "4/30/2023")])

table("TxPower", "TX power levels of the reference AP model (Site > tx_power_ap_model).",
      [("dbm_5ghz", "5 GHz TX power (dBm)"), ("mw_5ghz", "5 GHz power (mW)"), ("dbm_24ghz", "2.4 GHz TX power (dBm)"), ("mw_24ghz", "2.4 GHz power (mW)")],
      [("26", "400", "23", "200"), ("23", "200", "20", "100"), ("20", "100", "17", "50"), ("17", "50", "14", "25"),
       ("14", "25", "11", "12.5"), ("11", "12.5", "8", "6.25"), ("8", "6.25", "5", "3.13"), ("5", "3.13", "2", "1.56"),
       ("2", "1.56", "-1", "0.79"), ("-1", "0.79", "-4", "0.39")])

table("Sizing", "Subnet sizing guideline by site category.",
      [("category", "Site category"), ("mgmt_subnet", "WLAN management subnet"), ("client_subnet", "Client subnet (each)")],
      [("Small site (1–2 access switches)", "/28 (14 hosts)", "/25 (126 hosts)"),
       ("Medium site (3+ switches or multiple buildings)", "/26 (62 hosts)", "/24 (254 hosts)"),
       ("Large campus / hub site", "/24 (254 hosts)", "/22 (1022 hosts)")])

table("VLANs", "Management and client VLANs. Exactly one row must have role = management.",
      [("vlan_id", "VLAN number"), ("name", "VLAN name on the controller (WLANs reference this)"),
       ("role", "[management|client] – row type"), ("purpose", "Subnet use"),
       ("ipam_name", "Standard VLAN/subnet name for the IP request"), ("vrf", "VRF / routing domain (text only)"),
       ("svi", "Y/N – create an SVI with an IP on the controller"), ("svi_ip", "SVI IP (client VLANs; management uses Site values)"),
       ("svi_mask", "SVI mask"), ("description", "SVI description"),
       ("helpers", "DHCP helper addresses on the SVI, comma separated"),
       ("on_trunk", "Y/N – allow this VLAN on the uplink trunk (N for anchored-only VLANs)"),
       ("user_multiplier", "Client VLANs: addresses per user for sizing (e.g. 3)")],
      [("400", "MANAGEMENT", "management", "WLAN management for controllers and APs", "L3-WLAN-MGMT", "Global", "Y", "", "", "HQ1-WLAN-MGMT", "", "Y", ""),
       ("4050", "CORP-4050", "client", "Corporate devices (802.1X)", "L3-CORP-WLAN", "Global", "Y", "{CORP WLAN IP}", "{Subnet Mask}", "HQ1-WLAN-CORP", "", "Y", "3"),
       ("4060", "GUEST-4060", "client", "Guest internet access", "L3-GUEST-WLAN", "GUEST", "Y", "{GUEST WLAN IP}", "{Subnet Mask}", "HQ1-WLAN-GUEST", "", "Y", "2"),
       ("4070", "IOT-4070", "client", "Industrial / IoT devices", "L3-IOT-WLAN", "IOT", "Y", "{IOT WLAN IP}", "{Subnet Mask}", "HQ1-WLAN-IOT", "", "Y", "1"),
       ("4080", "BYOD-4080", "client", "Mobile / BYOD devices", "L3-BYOD-WLAN", "BYOD", "Y", "{BYOD WLAN IP}", "{Subnet Mask}", "HQ1-WLAN-BYOD", "", "Y", "3"),
       ("4090", "FACILITY-4090", "client", "Facility devices", "L3-FACILITY-WLAN", "FACILITY", "Y", "{FACILITY WLAN IP}", "{Subnet Mask}", "HQ1-WLAN-FACILITY", "", "Y", "1")])

table("Uplinks", "Controller physical interfaces: port-channel members and unused ports to shut down.",
      [("interface", "Interface name"), ("role", "[member|shutdown] – port-channel member or shut down"), ("description", "Interface description")],
      [("TenGigabitEthernet0/0/0", "member", "US-TX-HQ1-CORE1 Te1/0/1"),
       ("TenGigabitEthernet0/0/1", "member", "US-TX-HQ1-CORE2 Te1/0/1"),
       ("TenGigabitEthernet0/0/2", "member", "US-TX-HQ1-CORE1 Te1/0/2"),
       ("TenGigabitEthernet0/0/3", "member", "US-TX-HQ1-CORE2 Te1/0/2")])

table("RADIUS_Servers", "RADIUS servers for client authentication.",
      [("name", "Server name on the controller"), ("ip", "IPv4 address"), ("auth_port", "Auth port"), ("acct_port", "Accounting port"),
       ("timeout", "Timeout (s)"), ("retransmit", "Retransmits"), ("key", "Shared secret (secret)"),
       ("coa", "Y/N – also add as a CoA (dynamic-author) client")],
      [("NAC-VIP-AMER", "203.0.113.10", "1812", "1813", "4", "3", "{RADIUS Shared Secret}", "Y"),
       ("NAC-VIP-EMEA", "203.0.113.20", "1812", "1813", "4", "3", "{RADIUS Shared Secret}", "Y"),
       ("NAC-AMER-PSN01", "203.0.113.11", "1812", "1813", "4", "3", "{RADIUS Shared Secret}", "Y"),
       ("NAC-AMER-PSN02", "203.0.113.12", "1812", "1813", "4", "3", "{RADIUS Shared Secret}", "Y"),
       ("NAC-EMEA-PSN01", "203.0.113.21", "1812", "1813", "4", "3", "{RADIUS Shared Secret}", "Y"),
       ("NAC-EMEA-PSN02", "203.0.113.22", "1812", "1813", "4", "3", "{RADIUS Shared Secret}", "Y")])

table("RADIUS_Groups", "RADIUS server groups referenced by the AAA method lists.",
      [("name", "Group name"), ("servers", "Server names in priority order, comma separated"), ("deadtime", "Deadtime (minutes). Blank = global")],
      [("RADIUS-GROUP-AMERICAS", "NAC-VIP-AMER, NAC-VIP-EMEA", "5")])

table("RADIUS_CoA_Clients", "Extra RADIUS CoA (dynamic-author) clients besides RADIUS servers marked coa = Y.",
      [("ip", "CoA client IP"), ("key", "Server key (secret). Blank = no key")],
      [])

table("TACACS_Servers", "TACACS+ servers for admin authentication.",
      [("name", "Server name"), ("ip", "IPv4 address"), ("key", "Shared secret (secret)"), ("timeout", "Timeout (s)")],
      [("TAC-AMER-01", "203.0.113.31", "{TACACS Shared Secret}", "5"),
       ("TAC-AMER-02", "203.0.113.32", "{TACACS Shared Secret}", "5")])

table("TACACS_Groups", "TACACS+ server groups referenced by the AAA method lists.",
      [("name", "Group name"), ("servers", "Server names in priority order, comma separated")],
      [("TACACS-GROUP-AMERICAS", "TAC-AMER-01, TAC-AMER-02")])

table("AAA_Method_Lists", "AAA commands in order. stage: radius = RADIUS section, tacacs = TACACS+ section (staging), "
      "final = applied with the TACACS+ login switch-over at the end of the deployment.",
      [("stage", "[radius|tacacs|final] – where the command is applied"), ("line", "Full AAA command")],
      [("radius", "aaa authentication dot1x RADIUS-AUTHN-DOT1X group RADIUS-GROUP-AMERICAS"),
       ("radius", "aaa authorization network RADIUS-AUTHZ-NETWORK group RADIUS-GROUP-AMERICAS if-authenticated"),
       ("radius", "aaa accounting identity RADIUS-ACCT-IDENTITY start-stop group RADIUS-GROUP-AMERICAS"),
       ("tacacs", "aaa authentication login default local"),
       ("tacacs", "aaa authentication login TACACS-AUTHN-LOGIN group TACACS-GROUP-AMERICAS local"),
       ("tacacs", "aaa authorization exec TACACS-AUTHZ-EXEC group TACACS-GROUP-AMERICAS local if-authenticated"),
       ("tacacs", "aaa accounting exec TACACS-ACCT-EXEC start-stop group TACACS-GROUP-AMERICAS"),
       ("final", "no aaa authentication login default local"),
       ("final", "no aaa authorization exec default local"),
       ("final", "aaa authentication login default local group TACACS-GROUP-AMERICAS"),
       ("final", "aaa authorization exec default local group TACACS-GROUP-AMERICAS if-authenticated")])

table("NTP", "NTP servers.",
      [("server", "NTP server IP or host name"), ("prefer", "Y/N – preferred server")],
      [("203.0.113.123", "Y"), ("203.0.113.124", "N")])

WLAN_COLUMNS = [
    ("wlan_name", "WLAN profile name"), ("ssid", "Broadcast SSID"), ("wlan_id", "WLAN ID (unique)"),
    ("broadcast_ssid", "Y/N – broadcast the SSID"),
    ("wpa", "[wpa2|wpa3|wpa2+wpa3|none] – WPA version. none = open (e.g. web-auth only)"),
    ("akm", "Key management, comma separated: dot1x, dot1x-sha256, ft-dot1x, cckm, psk, ft-psk, sae, ft-sae"),
    ("psk", "Pre-shared key / SAE password (secret)"),
    ("ft", "[on|adaptive|off] – 802.11r Fast Transition"), ("pmf", "[none|optional|mandatory] – 802.11w PMF"),
    ("auth_list", "802.1X authentication list. Blank = none"), ("mac_filter_list", "MAC filtering (MAB) authorization list. Blank = none"),
    ("web_auth", "Y/N – web authentication"), ("web_auth_map", "Web-auth parameter map. Blank = global"),
    ("radio_policy", "Bands: all, or comma separated 24ghz, 5ghz, 6ghz"),
    ("band_select", "Y/N – band select"), ("client_steering", "Y/N – 6 GHz client steering"),
    ("dot11g_only", "Y/N – disable 802.11b rates (dot11bg 11g)"), ("dtim", "DTIM period for 2.4 and 5 GHz. Blank = default"),
    ("peer_blocking", "[none|drop|allow-private-group|forward-upstream] – client peer-to-peer blocking"),
    ("disable_chd", "Y/N – disable coverage hole detection"),
    ("wlan_extra_cli", "Extra WLAN sub-commands, one per line"),
    ("vlan", "Client VLAN name (from the VLANs sheet)"),
    ("policy_profile", "Policy profile name. Blank = POLICY-PROFILE-<WLAN NAME>"),
    ("policy_description", "Policy profile description. Blank = none"),
    ("aaa_override", "Y/N – allow AAA override"), ("aaa_policy", "Wireless AAA policy. Blank = default"),
    ("accounting_list", "Accounting list. Blank = none"), ("nac", "Y/N – NAC (RADIUS CoA) state"),
    ("dhcp_required", "Y/N – DHCP required"),
    ("exclusionlist", "Y/N – client exclusion (blocks repeated auth failures)"),
    ("exclusion_timeout", "Exclusion timeout (s). Blank = default"),
    ("idle_timeout", "Idle timeout (s). Blank = default"), ("session_timeout", "Session timeout (s, 0 = disabled). Blank = default"),
    ("flow_monitors", "[basic|assurance|none] – AVC flow monitors (assurance = Catalyst Center assurance monitors)"),
    ("mobility_anchors", "Guest anchors as ip:priority, comma separated. Blank = local switching"),
    ("qos_mode", "[fastlane|guest|enterprise-avc|voice|none] – AutoQoS mode"),
    ("service_policy_in", "Input service-policy. Blank = none"), ("service_policy_out", "Output service-policy. Blank = none"),
    ("policy_extra_cli", "Extra policy profile sub-commands, one per line"),
    ("purpose", "What the WLAN is for (shown in the guide)"),
]


def wlan_row(**values):
    return tuple(values.get(col, "") for col, _ in WLAN_COLUMNS)


_EXAMPLE_DOT1X = dict(broadcast_ssid="Y", wpa="wpa2", akm="dot1x, ft-dot1x", ft="on", pmf="none", auth_list="RADIUS-AUTHN-DOT1X",
                      web_auth="N", radio_policy="5ghz", band_select="N", client_steering="N", dot11g_only="N",
                      peer_blocking="none", disable_chd="Y", aaa_policy="AAA-POLICY-RADIUS", accounting_list="RADIUS-ACCT-IDENTITY",
                      dhcp_required="N", exclusionlist="N", idle_timeout="1800", session_timeout="86400",
                      flow_monitors="basic", qos_mode="fastlane")
_EXAMPLE_PSK = dict(_EXAMPLE_DOT1X, akm="ft-psk, psk", mac_filter_list="RADIUS-AUTHZ-NETWORK", radio_policy="all", dot11g_only="Y",
                    aaa_override="Y", nac="Y", idle_timeout="7200", session_timeout="0", qos_mode="enterprise-avc",
                    peer_blocking="allow-private-group", service_policy_in="AutoQos-4.0-wlan-ET-SSID-Input-AVC-Policy",
                    service_policy_out="AutoQos-4.0-wlan-ET-SSID-Output-Policy")

table("WLANs", "One row per WLAN: WLAN profile (SSID, security, radio) and its policy profile (VLAN, AAA, timers, QoS).",
      WLAN_COLUMNS,
      [wlan_row(**_EXAMPLE_DOT1X, wlan_name="Example-Corp", ssid="Example-Corp", wlan_id="1", vlan="CORP-4050",
                aaa_override="N", nac="N", policy_description="POLICY PROFILE Example-Corp", purpose="Corporate managed devices (802.1X)"),
       wlan_row(**_EXAMPLE_DOT1X, wlan_name="Example-Mobile", ssid="Example-Mobile", wlan_id="2", vlan="BYOD-4080",
                aaa_override="Y", nac="Y", policy_description="POLICY PROFILE Example-Mobile", purpose="Mobile / BYOD devices (802.1X)"),
       wlan_row(**dict(_EXAMPLE_PSK, peer_blocking="drop", dhcp_required="Y", idle_timeout="1800", session_timeout="28800",
                       qos_mode="guest", service_policy_in="AutoQos-4.0-wlan-GT-SSID-Input-Policy",
                       service_policy_out="AutoQos-4.0-wlan-GT-SSID-Output-Policy"),
                wlan_name="Example-Guest", ssid="Example-Guest", wlan_id="3", psk="{Guest PSK}", vlan="GUEST-4060",
                policy_description="POLICY PROFILE Example-Guest", purpose="Guest internet access with CWA portal"),
       wlan_row(**_EXAMPLE_PSK, wlan_name="Example-IoT", ssid="Example-IoT", wlan_id="4", psk="{IoT PSK}", vlan="IOT-4070",
                policy_description="POLICY PROFILE Example-IoT", purpose="Industrial IoT devices (MAC-registered)"),
       wlan_row(**_EXAMPLE_PSK, wlan_name="Example-Facility", ssid="Example-Facility", wlan_id="5", psk="{Facility PSK}",
                vlan="FACILITY-4090", policy_description="POLICY PROFILE Example-Facility", purpose="Facility devices (MAC-registered)")])

table("RF_Profiles", "RF profiles per band and density. Rates are Mbps values, comma separated (5.5 allowed).",
      [("band", "[5ghz|24ghz] – band"), ("name", "RF profile name"), ("density", "Density label shown in the guide"),
       ("description", "Description"), ("chan_width", "5 GHz channel width (20/40/80/160)"),
       ("dca_add_channels", "Extra DCA channels, comma separated"), ("rates_disable", "Rates to disable"),
       ("rates_mandatory", "Mandatory rates"), ("rates_supported", "Supported rates"),
       ("trap_clients", "Client trap threshold"), ("trap_interference", "Interference trap threshold (%)"),
       ("trap_utilization", "Utilization trap threshold (%)"), ("tx_power_max", "TPC max (dBm)"),
       ("tx_power_min", "TPC min (dBm)"), ("tpc_threshold", "TPC v1 threshold (dBm). Blank = default (-70)"),
       ("dca_remove_channels", "Channels removed from DCA, comma separated"),
       ("extra_cli", "Extra RF profile sub-commands, one per line")],
      [("5ghz", "RF-PROFILE-5GH-SD", "Standard", "RF PROFILE 5GHZ STANDARD DENSITY", "40", "165", "6, 9, 12, 18", "24", "", "30", "25", "75", "20", "11", ""),
       ("5ghz", "RF-PROFILE-5GH-HD", "High", "RF PROFILE 5GHZ HIGH DENSITY", "40", "165", "6, 9, 12, 18", "24", "", "40", "25", "75", "17", "8", "-65"),
       ("5ghz", "RF-PROFILE-5GH-LD", "Low", "RF PROFILE 5GHZ LOW DENSITY", "40", "165", "6, 9, 12, 18", "24", "", "30", "25", "75", "23", "14", "-60"),
       ("24ghz", "RF-PROFILE-24GH-SD", "Standard", "RF PROFILE 2.4GHZ STANDARD DENSITY", "", "", "1, 2, 5.5, 6, 9, 11", "24", "12", "30", "25", "75", "14", "5", ""),
       ("24ghz", "RF-PROFILE-24GH-HD", "High", "RF PROFILE 2.4GHZ HIGH DENSITY", "", "", "1, 2, 5.5, 6, 9, 11, 12, 18", "24", "", "40", "25", "75", "11", "2", ""),
       ("24ghz", "RF-PROFILE-24GH-LD", "Low", "RF PROFILE 2.4GHZ LOW DENSITY", "", "", "1, 2, 5.5, 6, 9, 11", "24", "12", "30", "25", "75", "17", "8", "-65")])

table("RRM_Global", "Global (network-level) RRM and radio parameters, one row per band.",
      [("band", "[5ghz|24ghz] – band"), ("dca_interval", "DCA interval (hours)"), ("dca_sensitivity", "[low|medium|high] – DCA sensitivity"),
       ("dca_add_channels", "Extra DCA channels"), ("chan_width", "5 GHz DCA channel width"),
       ("cleanair_event", "Y/N – DCA reacts to CleanAir events"), ("media_stream", "Y/N – media-stream / multicast-direct"),
       ("voice_cac", "Y/N – voice CAC (SIP + ACM)"), ("tsm", "Y/N – traffic stream metrics"),
       ("edca_profile", "EDCA profile (e.g. fastlane). Blank = default"), ("rrm_clients", "RRM profile client threshold"),
       ("rrm_foreign", "RRM profile foreign interference (%)"), ("rrm_utilization", "RRM profile utilization (%)"),
       ("rates_disable", "Rates to disable"), ("rates_mandatory", "Mandatory rates"), ("rates_supported", "Supported rates"),
       ("extra_cli", "Extra global band commands, one per line (full commands)")],
      [("5ghz", "8", "low", "165", "40", "Y", "Y", "Y", "Y", "fastlane", "30", "25", "75", "6, 9, 12, 18", "24", ""),
       ("24ghz", "8", "low", "", "", "Y", "Y", "Y", "Y", "fastlane", "30", "25", "75", "1, 2, 5.5, 6, 9, 11", "24", "12")])

table("Radio_Profiles", "Radio profiles setting the antenna count per radio slot.",
      [("name", "Radio profile name"), ("antenna_count", "Antenna count"), ("description", "Description")],
      [("RADIO-PROFILE-5GH-0ANT", "0", "RADIO PROFILE 5GHZ 0ANTENNA"),
       ("RADIO-PROFILE-5GH-4ANT", "4", "RADIO PROFILE 5GHZ 4ANTENNA"),
       ("RADIO-PROFILE-5GH-8ANT", "8", "RADIO PROFILE 5GHZ 8ANTENNA"),
       ("RADIO-PROFILE-24GH-4ANT", "4", "RADIO PROFILE 2.4GHZ 4ANTENNA")])

table("Site_Tags", "Site tags and their AP join profiles.",
      [("site_tag", "Site tag name"), ("ap_join_profile", "AP join profile name"), ("description", "Site tag description"),
       ("join_description", "AP join profile description"), ("country", "AP country code"), ("ntp_server", "AP NTP server"),
       ("syslog_host", "AP syslog host (255.255.255.255 = local broadcast)"),
       ("capwap_primary_name", "Primed primary controller name. Blank = none"),
       ("capwap_primary_ip", "Primed primary controller IP"),
       ("capwap_secondary_name", "Optional backup secondary controller name"), ("capwap_secondary_ip", "Optional backup secondary controller IP"),
       ("disable_usb", "Y/N – disable the AP USB port"),
       ("ap_mgmt_user", "Y/N – set the AP management user (Site > ap_mgmt_username/password/secret)"),
       ("extra_cli", "Extra AP join profile sub-commands, one per line"),
       ("tag_extra_cli", "Extra site tag sub-commands, one per line (e.g. flex-profile)")],
      [("SITE-TAG-HQ1", "AP-JOIN-PROFILE-HQ1", "SITE TAG HQ1", "AP JOIN PROFILE HQ1", "US", "203.0.113.123", "255.255.255.255",
        "US-TX-HQ1-WC01", "198.51.100.10", "", "", "Y", "Y")])

table("Policy_Tags", "Policy tags: which WLANs are broadcast where.",
      [("name", "Policy tag name"), ("description", "Description"), ("wlans", "WLAN profile names, comma separated")],
      [("POLICY-TAG-HQ1", "POLICY TAG HQ1", "Example-Corp, Example-Mobile, Example-Guest, Example-Facility"),
       ("POLICY-TAG-HQ1-IOT", "POLICY TAG HQ1 IOT AREAS", "Example-Corp, Example-Mobile, Example-Guest, Example-Facility, Example-IoT")])

table("RF_Tags", "RF tags: RF profiles per band plus radio profiles per slot (slot0 = 2.4 GHz, slot1/slot2 = 5 GHz).",
      [("name", "RF tag name"), ("description", "Description"), ("rf_profile_24ghz", "2.4 GHz RF profile"), ("rf_profile_5ghz", "5 GHz RF profile"),
       ("slot0_radio_profile", "2.4 GHz slot0 radio profile (blank = none)"), ("slot1_radio_profile", "5 GHz slot1 radio profile"),
       ("slot2_radio_profile", "5 GHz slot2 radio profile"),
       ("extra_cli", "Extra RF tag sub-commands, one per line (e.g. 6ghz-rf-policy)")],
      [("RF-TAG-HQ1", "RF TAG HQ1", "RF-PROFILE-24GH-SD", "RF-PROFILE-5GH-SD", "RADIO-PROFILE-24GH-4ANT", "RADIO-PROFILE-5GH-8ANT", "RADIO-PROFILE-5GH-0ANT"),
       ("RF-TAG-HQ1-HD", "RF TAG HQ1 HIGH DENSITY", "RF-PROFILE-24GH-HD", "RF-PROFILE-5GH-HD", "RADIO-PROFILE-24GH-4ANT", "RADIO-PROFILE-5GH-4ANT", "RADIO-PROFILE-5GH-4ANT"),
       ("RF-TAG-HQ1-LD", "RF TAG HQ1 LOW DENSITY", "RF-PROFILE-24GH-LD", "RF-PROFILE-5GH-LD", "RADIO-PROFILE-24GH-4ANT", "RADIO-PROFILE-5GH-8ANT", "RADIO-PROFILE-5GH-0ANT")])

table("Locations", "Location tags bundling a policy, RF and site tag. Each AP belongs to one location.",
      [("name", "Location name"), ("description", "Description"), ("policy_tag", "Policy tag"), ("rf_tag", "RF tag"),
       ("site_tag", "Site tag"), ("applies_to", "Which APs use it (shown in the guide)")],
      [("HQ1", "HQ1", "POLICY-TAG-HQ1", "RF-TAG-HQ1", "SITE-TAG-HQ1", "Default for all APs in the site"),
       ("HQ1-AUDITORIUM", "HQ1 AUDITORIUM", "POLICY-TAG-HQ1", "RF-TAG-HQ1-HD", "SITE-TAG-HQ1", "Auditorium / conference center (high density, dual 5 GHz)"),
       ("HQ1-CAFE", "HQ1 CAFE", "POLICY-TAG-HQ1", "RF-TAG-HQ1-LD", "SITE-TAG-HQ1", "Cafeteria and open areas (low density)"),
       ("HQ1-LAB", "HQ1 LAB", "POLICY-TAG-HQ1-IOT", "RF-TAG-HQ1", "SITE-TAG-HQ1", "IoT test lab (adds the IoT SSID)")])

table("AP_Filters", "Optional AP filters: assign tags by AP-name regular expression (priority 0 = evaluated first).",
      [("name", "Filter name"), ("priority", "Priority"), ("name_regex", "AP name regular expression"),
       ("policy_tag", "Policy tag"), ("rf_tag", "RF tag"), ("site_tag", "Site tag")],
      [])

table("AP_Static_Tags", "Optional static tag assignments per AP Ethernet MAC (take precedence over filters).",
      [("ap_mac", "AP Ethernet MAC (xxxx.xxxx.xxxx)"), ("policy_tag", "Policy tag"), ("rf_tag", "RF tag"), ("site_tag", "Site tag")],
      [])

table("Extra_Config", "Site-specific CLI the template does not model, pasted as-is. position: after_global, before_wlans "
      "(e.g. ACLs, parameter maps, flow monitors referenced by WLANs) or end.",
      [("position", "[after_global|before_wlans|end] – where the block is applied"), ("title", "Block title (guide heading)"),
       ("cli", "Configuration commands, one per line (config mode)")],
      [("end", "Syslog servers", "logging host {Syslog Server IP}")])

table("Admin_ACL", "Networks allowed to manage the controller (VTY and HTTPS). A final 'deny any' is added automatically.",
      [("action", "[permit|deny] – action"), ("network", "Network or host address"), ("wildcard", "Wildcard mask (blank for a single host)"), ("note", "Comment (guide only)")],
      [("permit", "203.0.113.0", "0.0.0.255", "NOC and jump hosts"),
       ("permit", "198.51.100.0", "0.0.0.255", "WLAN management subnet")])

table("SNMP_Hosts", "SNMPv3 trap receivers (used when Site > snmp_v3 = Y).",
      [("ip", "Monitoring server IP"), ("note", "Comment (guide only)")],
      [("{Monitoring Server IP}", "Primary monitoring server")])

table("Findings", "Optional findings and recommendations shown as an appendix of the guide.",
      [("severity", "[High|Medium|Low|Info] – severity"), ("area", "Area"), ("finding", "What was found"),
       ("recommendation", "Suggested action")],
      [])

table("Procedure", "Deployment procedure steps. level 1 = step, 2 = sub-step. Text may use {{ }} parameters.",
      [("level", "[1|2] – list level"), ("text", "Step text")],
      [("1", "Assess the site requirements and create the WLAN design:"),
       ("2", "Is this an enterprise (business) or an industrial network site?"),
       ("2", "How many users will the site support?"),
       ("2", "What is the site category (see the Sizing table)?"),
       ("2", "Which hub or data center does the site WAN connect to?"),
       ("2", "Do any areas need special RF design (high client density, high ceilings, outdoor, hazardous locations)?"),
       ("1", "Estimate the AP count at 1 AP per {{ site.users_per_ap }} users (about {{ calc.ap_estimate }} APs for {{ site.user_count }} users)."),
       ("1", "Request a hardware quote: controllers, APs, power supplies, SFPs, AP licenses/subscriptions and controller support."),
       ("1", "Request a quote for the copper and fiber cabling needed."),
       ("1", "Request and schedule the Wi-Fi site survey."),
       ("1", "Perform the site survey to confirm the AP count, locations, models, mounting and external antennas."),
       ("1", "Update the bill of materials after the survey (mounts, antennas, accessories)."),
       ("1", "Submit the procurement request."),
       ("1", "Submit the {{ doc.ipam_process }}s for every VLAN in the IP Subnet and VLAN Plan."),
       ("1", "Request {{ doc.nac_system }} onboarding of the controller management IP(s) as RADIUS network devices."),
       ("1", "Request firewall rules if the controller or clients are behind a firewall (RADIUS, TACACS+, NTP, DNS, SNMP, CAPWAP UDP 5246-5247)."),
       ("1", "Request cabling and AP installation; schedule AP installation after the controller is online in production."),
       ("1", "Confirm AP locations, mounting and cable runs with the installer."),
       ("1", "Confirm controller rack space, location and power."),
       ("1", "Stage the controller(s) with the initial configuration."),
       ("1", "Raise the network change with a change plan for the controller installation and configuration."),
       ("1", "Create change tasks to rack the controller, connect the uplinks and patch the APs."),
       ("1", "Communicate the change schedule and impact to stakeholders."),
       ("1", "Complete the peer review."),
       ("1", "Submit the change for {{ doc.change_board }} approval."),
       ("1", "Implement the change: configure the switch ports for the controller and APs."),
       ("1", "Power up and connect the controller; confirm network connectivity and remote access."),
       ("1", "Upgrade the controller to the standard software version."),
       ("1", "Complete HA pairing when two controllers are used."),
       ("1", "Apply the full production configuration."),
       ("1", "Deploy and connect the APs."),
       ("1", "Verify that the APs join the correct controller."),
       ("1", "Name the APs on the controller and in the switch port descriptions."),
       ("1", "Assign the APs to the correct location tags."),
       ("1", "Test the Wi-Fi services and client connectivity."),
       ("1", "Request onboarding into TACACS+ ({{ doc.tacacs_system }}), DNS and the {{ doc.monitoring_tool }}."),
       ("1", "Close the network change."),
       ("1", "Enable TACACS+ admin login on the controller."),
       ("1", "Create or update the AP floor maps."),
       ("1", "Perform a post-deployment validation survey to confirm coverage and signal levels.")])


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def yes(value) -> bool:
    return str(value).strip().lower() in {"y", "yes", "true", "1", "x"}


def csv(value) -> list[str]:
    return [item.strip() for item in re.split(r"[,\n]", str(value or "")) if item.strip()]


def rate_token(rate: str) -> str:
    """'5.5' -> 'RATE_5_5M', '24' -> 'RATE_24M'."""
    return "RATE_" + str(rate).replace(".", "_") + "M"


def is_placeholder(value) -> bool:
    text = str(value).strip()
    return text.startswith("{") and text.endswith("}") and "{{" not in text


def md_cell(value) -> str:
    return str(value).replace("|", "\\|").replace("\n", " ")


def norm(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, (dt.datetime, dt.date)):
        return value.strftime("%Y-%m-%d")
    return str(value).strip()


# ---------------------------------------------------------------------------
# init: write the parameters workbook
# ---------------------------------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def _dropdown(ws, help_text: str, cell_range: str) -> None:
    """Add an Excel drop-down when the help text starts with 'Y/N' or '[a|b|c]'."""
    options = "Y,N" if help_text.startswith("Y/N") else None
    match = re.match(r"\[([^\]]+)\]", help_text)
    if match:
        options = match.group(1).replace("|", ",")
    if options:
        validation = DataValidation(type="list", formula1=f'"{options}"', allow_blank=True)
        ws.add_data_validation(validation)
        validation.add(cell_range)


def init_workbook(path: Path) -> None:
    if path.exists():
        sys.exit(f"ERROR: {path} already exists – choose a new file name.")
    wb = openpyxl.Workbook()
    readme = wb.active
    readme.title = "README"
    readme.append(["Sheet", "What it holds"])
    readme.append(["", "Fill in every sheet, then run:  uv run build_guide.py build <this file>. "
                       "Values in {braces} stay as placeholders. Secrets are written to the CLI files but masked in the Word guide."])
    for name, spec in SCHEMA.items():
        readme.append([name, spec["about"]])
    for cell in readme[1]:
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
    readme.column_dimensions["A"].width = 18
    readme.column_dimensions["B"].width = 130

    for name, spec in SCHEMA.items():
        ws = wb.create_sheet(name)
        if spec["kind"] == "kv":
            ws.append(["Parameter", "Value", "Description"])
            for key, value, help_text in spec["rows"]:
                ws.append([key, value, help_text])
                _dropdown(ws, help_text, f"B{ws.max_row}")
            widths = {"A": 28, "B": 60, "C": 90}
        else:
            ws.append([col for col, _ in spec["columns"]])
            for idx, (_, help_text) in enumerate(spec["columns"], start=1):
                ws.cell(1, idx).comment = Comment(help_text, "template")
                letter = openpyxl.utils.get_column_letter(idx)
                _dropdown(ws, help_text, f"{letter}2:{letter}500")
            for row in spec["rows"]:
                ws.append(list(row))
            widths = {}
            for idx, (col, _) in enumerate(spec["columns"], start=1):
                longest = max([len(col)] + [len(str(r[idx - 1])) for r in spec["rows"]])
                widths[openpyxl.utils.get_column_letter(idx)] = min(max(12, longest + 2), 70)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.number_format = "@"
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        for cell in ws[1]:
            cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        for letter, width in widths.items():
            ws.column_dimensions[letter].width = width
        ws.freeze_panes = "A2"
    wb.save(path)
    print(f"Created {path}\nFill it in, then run:  uv run {Path(__file__).name} build \"{path}\"")


# ---------------------------------------------------------------------------
# build: load, derive, validate, render
# ---------------------------------------------------------------------------
class Problems:
    def __init__(self):
        self.errors: list[str] = []
        self.warnings: list[str] = []

    def error(self, msg):
        self.errors.append(msg)

    def warn(self, msg):
        self.warnings.append(msg)


def load_workbook(path: Path, problems: Problems) -> dict:
    wb = openpyxl.load_workbook(path, data_only=True)
    data: dict = {}
    for name, spec in SCHEMA.items():
        if name not in wb.sheetnames:
            if spec["kind"] == "kv":
                problems.error(f"Sheet '{name}' is missing")
            else:  # optional table added in a later template version
                problems.warn(f"Sheet '{name}' is missing – treated as empty")
            data[name] = {} if spec["kind"] == "kv" else []
            continue
        ws = wb[name]
        if spec["kind"] == "kv":
            values = {}
            for key, value, *_ in ws.iter_rows(min_row=2, values_only=True):
                if key:
                    values[str(key).strip()] = norm(value)
            for key, sample, _ in spec["rows"]:
                if key not in values:
                    problems.warn(f"{name}: parameter '{key}' missing – using the sample value '{sample}'")
                    values[key] = sample
            data[name] = values
        else:
            header = [norm(c) for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
            expected = [col for col, _ in spec["columns"]]
            missing = [col for col in expected if col not in header]
            if missing:  # columns added in a later template version are treated as blank
                problems.warn(f"{name}: column(s) {', '.join(missing)} missing – treated as blank")
            rows = []
            for raw in ws.iter_rows(min_row=2, values_only=True):
                if raw is None or all(v in (None, "") for v in raw):
                    continue
                row = {col: "" for col in expected}
                row.update({header[i]: norm(v) for i, v in enumerate(raw) if i < len(header) and header[i]})
                rows.append(row)
            data[name] = rows
    return data


def render_kv(env: jinja2.Environment, data: dict) -> None:
    """Allow Document/Site values to reference each other with {{ }} (two passes)."""
    for _ in range(2):
        ctx = {"doc": data["Document"], "site": data["Site"]}
        for sheet in ("Document", "Site"):
            for key, value in data[sheet].items():
                if "{{" in value or "{%" in value:
                    data[sheet][key] = env.from_string(value).render(ctx)


def prefix_for(hosts: int) -> int:
    """Smallest IPv4 prefix holding `hosts` usable addresses plus network, broadcast and gateway."""
    return max(1, min(30, 32 - math.ceil(math.log2(max(hosts, 1) + 3))))


def build_context(data: dict, params_path: Path, problems: Problems) -> dict:
    doc, site = data["Document"], data["Site"]
    ctx: dict = {"doc": doc, "site": site}
    for name in SCHEMA:
        if SCHEMA[name]["kind"] == "table":
            ctx[name.lower()] = data[name]

    # --- VLANs
    vlans = data["VLANs"]
    mgmt_rows = [v for v in vlans if v["role"].lower() == "management"]
    if len(mgmt_rows) != 1:
        problems.error("VLANs: exactly one row must have role = management")
    mgmt = mgmt_rows[0] if mgmt_rows else {"vlan_id": "1", "name": "MANAGEMENT", "description": ""}
    client_vlans = [v for v in vlans if v["role"].lower() == "client"]
    vlan_names = {v["name"] for v in vlans}
    ctx["mgmt"], ctx["client_vlans"] = mgmt, client_vlans

    # --- Controller units and HA addressing
    ha = yes(site["wlc_ha_enabled"])
    units = [{"role": "primary", "hostname": site["wlc_hostname"], "mgmt_ip": site["wlc_mgmt_ip"],
              "service_port_ip": site["service_port_ip"]}]
    ha_ips = {}
    try:
        mgmt_ip = ipaddress.ip_address(site["wlc_mgmt_ip"])
        network = ipaddress.ip_network(f"{site['wlc_mgmt_ip']}/{site['wlc_mgmt_mask']}", strict=False)
        ipaddress.ip_address(site["wlc_mgmt_gateway"])
        if ipaddress.ip_address(site["wlc_mgmt_gateway"]) not in network:
            problems.error("Site: wlc_mgmt_gateway is not in the management subnet")
        if ha:
            for key, offset in (("wlc_ha_mgmt_ip", 1), ("rmi_primary_ip", 2), ("rmi_secondary_ip", 3)):
                value = site[key] or str(mgmt_ip + offset)
                if ipaddress.ip_address(value) not in network:
                    problems.error(f"Site: {key} {value} is outside the management subnet {network}")
                ha_ips[key] = value
            if len({site["wlc_mgmt_ip"], site["wlc_mgmt_gateway"], *ha_ips.values()}) != 5:
                problems.error("Site: management, gateway, HA and RMI IPs must all be different")
    except ValueError as exc:
        problems.error(f"Site: invalid management addressing ({exc})")
    if ha:
        units.append({"role": "secondary", "hostname": site["wlc_ha_hostname"],
                      "mgmt_ip": ha_ips.get("wlc_ha_mgmt_ip", "{Secondary WLC Management IP}"),
                      "service_port_ip": site["service_port_ip_secondary"]})
    ctx["ha"], ctx["ha_ips"], ctx["units"] = ha, ha_ips, units

    # --- Sizing
    users = int(site["user_count"]) if site["user_count"].isdigit() else 0
    per_ap = int(site["users_per_ap"]) if site["users_per_ap"].isdigit() and int(site["users_per_ap"]) else 10
    ap_estimate = math.ceil(users / per_ap) if users else 0
    sizing = []
    for v in vlans:
        if v["role"].lower() == "management":
            hosts = ap_estimate + (4 if ha else 1)
            basis = f"{ap_estimate} APs + {4 if ha else 1} controller IPs"
        else:
            mult = float(v["user_multiplier"] or 1)
            hosts = math.ceil(users * mult)
            basis = f"{users} users x {v['user_multiplier'] or 1}"
        sizing.append({"vlan": v, "hosts": hosts, "basis": basis, "prefix": f"/{prefix_for(hosts)}" if hosts else "–"})
    ctx["calc"] = {"users": users, "ap_estimate": ap_estimate, "sizing": sizing}

    # --- AAA method lists (names referenced by WLANs and lines)
    aaa_lines = data["AAA_Method_Lists"]
    for a in aaa_lines:
        a["stage"] = a["stage"].lower()
        if a["stage"] not in {"radius", "tacacs", "final"}:
            problems.error(f"AAA_Method_Lists: stage must be radius, tacacs or final ('{a['line']}')")
    ctx["aaa_lines"] = aaa_lines
    aaa_text = "\n".join(a["line"] for a in aaa_lines)

    def defined_list(kind: str, name: str) -> bool:
        return bool(re.search(rf"aaa {kind} {re.escape(name)}(\s|$)", aaa_text))

    # --- Extra configuration blocks
    extras = data["Extra_Config"]
    for e in extras:
        e["position"] = e["position"].lower() or "end"
        if e["position"] not in {"after_global", "before_wlans", "end"}:
            problems.error(f"Extra_Config '{e['title']}': position must be after_global, before_wlans or end")
    ctx["extras"] = {pos: [e for e in extras if e["position"] == pos] for pos in ("after_global", "before_wlans", "end")}
    extra_text = "\n".join(e["cli"] for e in extras)

    # --- WLANs
    wlans = data["WLANs"]
    seen_ids, seen_names = set(), set()
    akm_lines = {"dot1x-sha256": "dot1x-sha256", "ft-dot1x": "ft dot1x", "cckm": "cckm", "psk": "psk",
                 "ft-psk": "ft psk", "sae": "sae", "ft-sae": "ft sae"}
    for w in wlans:
        tag = f"WLANs '{w['wlan_name'] or '?'}'"
        if not w["wlan_name"] or not w["ssid"]:
            problems.error(f"{tag}: wlan_name and ssid are required")
        if w["wlan_id"] in seen_ids:
            problems.error(f"{tag}: duplicate wlan_id {w['wlan_id']}")
        if w["wlan_name"] in seen_names:
            problems.error(f"{tag}: duplicate wlan_name")
        seen_ids.add(w["wlan_id"])
        seen_names.add(w["wlan_name"])
        w["wpa"] = (w["wpa"] or "wpa2").lower()
        if w["wpa"] not in {"wpa2", "wpa3", "wpa2+wpa3", "none"}:
            problems.error(f"{tag}: wpa must be wpa2, wpa3, wpa2+wpa3 or none")
        w["akm_list"] = [a.lower() for a in csv(w["akm"])] if w["wpa"] != "none" else []
        for a in w["akm_list"]:
            if a != "dot1x" and a not in akm_lines:
                problems.error(f"{tag}: unknown akm '{a}'")
        w["akm_cli"] = [akm_lines[a] for a in w["akm_list"] if a in akm_lines]
        w["uses_key"] = any(a in {"psk", "ft-psk", "sae", "ft-sae"} for a in w["akm_list"])
        if w["uses_key"] and not w["psk"]:
            problems.error(f"{tag}: PSK/SAE WLAN without a psk value")
        if w["wpa"] != "none" and not w["akm_list"]:
            problems.error(f"{tag}: akm is required unless wpa = none")
        w["ft"] = (w["ft"] or "adaptive").lower()
        if w["ft"] not in {"on", "adaptive", "off"}:
            problems.error(f"{tag}: ft must be on, adaptive or off")
        if any(a.startswith("ft-") for a in w["akm_list"]) and w["ft"] != "on":
            problems.error(f"{tag}: an ft-* akm needs ft = on")
        w["pmf"] = (w["pmf"] or "none").lower()
        if w["pmf"] not in {"none", "optional", "mandatory"}:
            problems.error(f"{tag}: pmf must be none, optional or mandatory")
        if "wpa3" in w["wpa"] and w["pmf"] == "none":
            problems.error(f"{tag}: WPA3 requires pmf optional or mandatory")
        w["bands"] = [] if w["radio_policy"].lower() in {"", "all"} else [b.lower() for b in csv(w["radio_policy"])]
        for b in w["bands"]:
            if b not in {"24ghz", "5ghz", "6ghz"}:
                problems.error(f"{tag}: unknown band '{b}' in radio_policy")
        if w["vlan"] and w["vlan"] not in vlan_names and w["vlan"] not in {v["vlan_id"] for v in vlans}:
            problems.error(f"{tag}: vlan '{w['vlan']}' is not defined in the VLANs sheet")
        if w["qos_mode"] and w["qos_mode"] not in {"fastlane", "guest", "enterprise-avc", "voice", "none"}:
            problems.error(f"{tag}: unknown qos_mode '{w['qos_mode']}'")
        if w["peer_blocking"] and w["peer_blocking"] not in {"none", "drop", "allow-private-group", "forward-upstream"}:
            problems.error(f"{tag}: unknown peer_blocking '{w['peer_blocking']}'")
        if w["flow_monitors"] and w["flow_monitors"] not in {"basic", "assurance", "none"}:
            problems.error(f"{tag}: flow_monitors must be basic, assurance or none")
        w["anchors"] = []
        for item in csv(w["mobility_anchors"]):
            ip, _, prio = item.partition(":")
            w["anchors"].append({"ip": ip.strip(), "priority": prio.strip()})
        for kind, col in (("authentication dot1x", "auth_list"), ("authorization network", "mac_filter_list"),
                          ("accounting identity", "accounting_list")):
            if w[col] and not defined_list(kind, w[col]):
                problems.warn(f"{tag}: {col} '{w[col]}' is not defined in AAA_Method_Lists")
        if w["web_auth_map"] and w["web_auth_map"] != site["guest_webauth_map"] \
                and f"parameter-map type webauth {w['web_auth_map']}" not in extra_text:
            problems.warn(f"{tag}: web_auth_map '{w['web_auth_map']}' is not defined (Site guest map or Extra_Config)")
        auto = "POLICY-PROFILE-" + re.sub(r"[^A-Z0-9]+", "-", w["wlan_name"].upper()).strip("-")
        w["policy_profile"] = w["policy_profile"] or auto[:MAX_NAME]
        if len(auto) > MAX_NAME and w["policy_profile"] == auto[:MAX_NAME]:
            problems.warn(f"{tag}: policy profile name truncated to {MAX_NAME} characters: {w['policy_profile']}")
        if not yes(w["exclusionlist"]):
            problems.warn(f"{tag}: client exclusion is disabled (no protection against repeated authentication failures)")
        w["security_summary"] = wlan_security_summary(w)
    wlan_by_name = {w["wlan_name"]: w for w in wlans}
    ctx["wlans"], ctx["wlan_by_name"] = wlans, wlan_by_name

    # --- AAA server references
    radius_names = {s["name"] for s in data["RADIUS_Servers"]}
    for g in data["RADIUS_Groups"]:
        for s in csv(g["servers"]):
            if s not in radius_names:
                problems.error(f"RADIUS_Groups '{g['name']}': server '{s}' is not in RADIUS_Servers")
    tacacs_names = {s["name"] for s in data["TACACS_Servers"]}
    for g in data["TACACS_Groups"]:
        for s in csv(g["servers"]):
            if s not in tacacs_names:
                problems.error(f"TACACS_Groups '{g['name']}': server '{s}' is not in TACACS_Servers")
    groups = {g["name"] for g in data["RADIUS_Groups"] + data["TACACS_Groups"]}
    for a in aaa_lines:
        for g in re.findall(r"\bgroup (\S+)", a["line"]):
            if g not in groups and g not in {"radius", "tacacs+", "ldap"}:
                problems.error(f"AAA_Method_Lists: group '{g}' is not defined ('{a['line']}')")
    for key in ("con_login_list", "vty_login_list", "http_login_list"):
        if site[key] and site[key] != "default" and not defined_list("authentication login", site[key]):
            problems.warn(f"Site: {key} '{site[key]}' is not defined in AAA_Method_Lists")
    ctx["coa_clients"] = ([{"ip": s["ip"], "key": s["key"]} for s in data["RADIUS_Servers"] if yes(s["coa"])]
                          + data["RADIUS_CoA_Clients"])

    # --- RF, radio, tags, locations, filters
    rf = {(p["band"].lower(), p["name"]) for p in data["RF_Profiles"]}
    radio = {p["name"] for p in data["Radio_Profiles"]}
    for t in data["RF_Tags"]:
        if t["rf_profile_24ghz"] and ("24ghz", t["rf_profile_24ghz"]) not in rf:
            problems.error(f"RF_Tags '{t['name']}': 2.4 GHz RF profile '{t['rf_profile_24ghz']}' not found")
        if t["rf_profile_5ghz"] and ("5ghz", t["rf_profile_5ghz"]) not in rf:
            problems.error(f"RF_Tags '{t['name']}': 5 GHz RF profile '{t['rf_profile_5ghz']}' not found")
        for slot in ("slot0_radio_profile", "slot1_radio_profile", "slot2_radio_profile"):
            if t[slot] and t[slot] not in radio:
                problems.error(f"RF_Tags '{t['name']}': {slot} '{t[slot]}' not in Radio_Profiles")
    for t in data["Policy_Tags"]:
        t["wlan_list"] = csv(t["wlans"])
        for name in t["wlan_list"]:
            if name not in wlan_by_name:
                problems.error(f"Policy_Tags '{t['name']}': WLAN '{name}' is not in the WLANs sheet")
    policy_tags = {t["name"] for t in data["Policy_Tags"]} | {"default-policy-tag"}
    rf_tags = {t["name"] for t in data["RF_Tags"]} | {"default-rf-tag"}
    site_tags = {t["site_tag"] for t in data["Site_Tags"]} | {"default-site-tag"}
    tag_rows = ([("Locations", r["name"], r) for r in data["Locations"]] + [("AP_Filters", r["name"], r) for r in data["AP_Filters"]]
                + [("AP_Static_Tags", r["ap_mac"], r) for r in data["AP_Static_Tags"]])
    for sheet, label, row in tag_rows:
        for col, names in (("policy_tag", policy_tags), ("rf_tag", rf_tags), ("site_tag", site_tags)):
            if row[col] and row[col] not in names:
                problems.error(f"{sheet} '{label}': {col} '{row[col]}' is not defined")
    for r in data["AP_Static_Tags"]:
        if not re.fullmatch(r"[0-9a-f]{4}\.[0-9a-f]{4}\.[0-9a-f]{4}", r["ap_mac"].lower()):
            problems.error(f"AP_Static_Tags: '{r['ap_mac']}' is not a MAC address in xxxx.xxxx.xxxx format")
    static_summary: dict = {}
    for r in data["AP_Static_Tags"]:
        key = (r["policy_tag"], r["rf_tag"], r["site_tag"])
        static_summary[key] = static_summary.get(key, 0) + 1
    ctx["static_summary"] = [{"policy_tag": k[0], "rf_tag": k[1], "site_tag": k[2], "count": n}
                             for k, n in sorted(static_summary.items(), key=lambda kv: -kv[1])]

    # --- Name lengths / spaces
    named = ([("WLAN profile", w["wlan_name"]) for w in wlans] + [("Policy profile", w["policy_profile"]) for w in wlans]
             + [("RF profile", p["name"]) for p in data["RF_Profiles"]] + [("Radio profile", p["name"]) for p in data["Radio_Profiles"]]
             + [("Policy tag", t["name"]) for t in data["Policy_Tags"]] + [("RF tag", t["name"]) for t in data["RF_Tags"]]
             + [("Site tag", t["site_tag"]) for t in data["Site_Tags"]] + [("AP join profile", t["ap_join_profile"]) for t in data["Site_Tags"]])
    for kind, name in named:
        if len(name) > MAX_NAME:
            problems.warn(f"{kind} name longer than {MAX_NAME} characters: {name}")
        if " " in name:
            problems.error(f"{kind} name contains a space: '{name}'")

    if site["banner_delimiter"] and site["banner_delimiter"] in site["login_banner"]:
        problems.error("Site: banner_delimiter appears inside login_banner")
    if yes(site["mgmt_via_wireless"]):
        problems.warn("Site: mgmt_via_wireless = Y lets wireless clients reach controller management")
    if yes(site["mgmt_vlan_native"]):
        problems.warn("Site: management VLAN is native (untagged) on the uplink; Cisco recommends tagging it")
    ctx["ntp_acl_entries"] = csv(site["ntp_acl_entries"]) or [n["server"] for n in data["NTP"]]
    ctx["uplink_members"] = [u for u in data["Uplinks"] if u["role"] == "member"]
    ctx["trunk_vlans"] = [v for v in client_vlans if yes(v["on_trunk"])]

    ctx["build"] = {"date": dt.date.today().isoformat(), "params_file": params_path.name}
    return ctx


def wlan_security_summary(w: dict) -> str:
    if w["wpa"] == "none":
        parts = ["Open"]
    else:
        names = {"dot1x": "802.1X", "dot1x-sha256": "802.1X-SHA256", "ft-dot1x": "FT-802.1X", "cckm": "CCKM",
                 "psk": "PSK", "ft-psk": "FT-PSK", "sae": "SAE", "ft-sae": "FT-SAE"}
        parts = [w["wpa"].upper().replace("+", "/"), " + ".join(names.get(a, a) for a in w["akm_list"])]
        if w["pmf"] != "none":
            parts.append(f"PMF {w['pmf']}")
    if w["mac_filter_list"]:
        parts.append("MAC filtering")
    if yes(w["web_auth"]):
        parts.append("web-auth" + (f" ({w['web_auth_map']})" if w["web_auth_map"] else ""))
    return ", ".join(parts)


SECRET_SITE_KEYS = ("temp_password", "lr_admin_password", "lr_enable_secret", "lr_line_password",
                    "snmp_auth_password", "snmp_priv_password", "ap_mgmt_password", "ap_mgmt_secret")


def masked_copy(ctx: dict) -> tuple[dict, list[str]]:
    """Copy of the context with every real secret replaced by a {placeholder} label."""
    masked = copy.deepcopy(ctx)
    real = []

    def mask(container, key, label, where):
        value = container.get(key, "")
        if value and not is_placeholder(value):
            container[key] = "{" + label + "}"
            real.append(where)

    for key in SECRET_SITE_KEYS:
        mask(masked["site"], key, key.replace("_", " ").title(), f"Site.{key}")
    for s in masked["radius_servers"]:
        mask(s, "key", f"RADIUS Shared Secret {s['name']}", f"RADIUS_Servers.{s['name']}")
    for c in masked["coa_clients"]:
        mask(c, "key", f"CoA Key {c['ip']}", f"CoA client {c['ip']}")
    for s in masked["tacacs_servers"]:
        mask(s, "key", f"TACACS Shared Secret {s['name']}", f"TACACS_Servers.{s['name']}")
    for w in masked["wlans"]:
        mask(w, "psk", f"{w['ssid']} PSK", f"WLANs.{w['wlan_name']}")
    masked["wlan_by_name"] = {w["wlan_name"]: w for w in masked["wlans"]}
    return masked, real


def make_env() -> jinja2.Environment:
    env = jinja2.Environment(loader=jinja2.FileSystemLoader(str(TEMPLATES)), undefined=jinja2.StrictUndefined,
                             trim_blocks=True, lstrip_blocks=True, keep_trailing_newline=True)
    env.globals.update(yes=yes, csv=csv)
    env.filters.update(rate=rate_token, cell=md_cell)

    @jinja2.pass_context
    def render_text(context, text):
        return context.environment.from_string(str(text)).render(context.get_all())

    env.filters["render"] = render_text
    return env


CLI_STAGES = [
    # (file suffix, template, title, applies when)
    ("01_initial_primary", "cli/initial.j2", "Stage 1 – Initial configuration (console), primary", lambda c: True),
    ("01_initial_secondary", "cli/initial.j2", "Stage 1 – Initial configuration (console), secondary", lambda c: c["ha"]),
    ("02_upgrade", "cli/upgrade.j2", "Stage 2 – Software upgrade (run step by step on each controller)", lambda c: True),
    ("03_ha_primary", "cli/ha_primary.j2", "Stage 3 – HA pairing, primary", lambda c: c["ha"]),
    ("03_ha_secondary", "cli/ha_secondary.j2", "Stage 3 – HA pairing, secondary", lambda c: c["ha"]),
    ("04_full_config", "cli/full_config.j2", "Stage 4 – Full production configuration", lambda c: True),
    ("05_enable_tacacs", "cli/enable_tacacs.j2", "Stage 5 – Enable TACACS+ admin login", lambda c: True),
]

PLACEHOLDER_RE = re.compile(r"\{(?!\{)[A-Za-z][^{}\n]*\}")


WORD_FIND_SCRIPT = """
on run argv
    set target to (POSIX file (item 1 of argv)) as text
    tell application "Microsoft Word"
        repeat with i from 1 to (count of documents)
            if (full name of document i) is target then return "open"
        end repeat
    end tell
    return "closed"
end run
"""

WORD_PROCESS_SCRIPT = """
on run argv
    set target to (POSIX file (item 1 of argv)) as text
    set pdfPath to ""
    if (item 2 of argv) is not "" then set pdfPath to (POSIX file (item 2 of argv)) as text -- convert outside Word's tell block
    with timeout of 280 seconds
        tell application "Microsoft Word"
            set d to missing value
            repeat with i from 1 to (count of documents)
                if (full name of document i) is target then set d to document i
            end repeat
            if d is missing value then error "the guide is not open in Word"
            try
                compute statistics d statistic statistic pages -- forces full pagination first
            end try
            update table of contents 1 of d
            save d
            if pdfPath is not "" then save as d file name pdfPath file format format PDF
            close d saving no
        end tell
    end timeout
    return "done"
end run
"""


def word_process(docx_path: Path, pdf_path: Path | None = None, open_timeout: int = 120) -> tuple[bool, str]:
    """Let Microsoft Word (macOS) lay out the guide, fill in the contents page numbers, save, optionally export a PDF.

    Each step is a separate short AppleScript call: a single long script that keeps querying Word while it opens
    a document starves Word and the open never completes."""
    import subprocess
    import time

    target = str(Path(docx_path).resolve())  # Word reports resolved paths (/private/var, not /var)

    def osa(script, *args, timeout=60):
        return subprocess.run(["osascript", "-", *args], input=script, capture_output=True, text=True, timeout=timeout)

    def error(result):
        return re.sub(r"^\d+:\d+: execution error: ", "", result.stderr.strip()) or "unknown error"
    try:
        found = osa(WORD_FIND_SCRIPT, target, timeout=120)
        if found.returncode:
            return False, f"Microsoft Word is not available ({error(found)})"
        if found.stdout.strip() == "open":
            return False, "The guide is already open in Word – close it and build again"
        opened = osa('on run argv\n set f to POSIX file (item 1 of argv)\n tell application "Microsoft Word" to open f\nend run',
                     target, timeout=180)
        if opened.returncode:
            return False, f"Word could not open the guide ({error(opened)})"
        deadline = time.time() + open_timeout
        while time.time() < deadline:
            time.sleep(1)
            if osa(WORD_FIND_SCRIPT, target, timeout=60).stdout.strip() == "open":
                break
        else:
            return False, "Word did not finish opening the guide – check Word for a waiting dialog"
        done = osa(WORD_PROCESS_SCRIPT, target, str(Path(pdf_path).resolve()) if pdf_path else "", timeout=300)
        if done.returncode:
            return False, f"Word could not update the guide ({error(done)})"
    except (FileNotFoundError, subprocess.TimeoutExpired) as exc:
        return False, f"Word step skipped ({exc.__class__.__name__})"
    return True, "Word filled in the contents page numbers" + (" and exported the PDF" if pdf_path else "")


def update_toc_with_word(docx_path: Path) -> str:
    ok, message = word_process(docx_path)
    return message if ok else f"{message} – update the contents in Word manually"


def build(params: Path, out_dir: Path | None, use_word: bool = False) -> int:
    problems = Problems()
    data = load_workbook(params, problems)
    env = make_env()
    if not problems.errors:
        render_kv(env, data)
        ctx = build_context(data, params, problems)
    if problems.errors:
        print("Build stopped – fix these errors in the workbook:")
        for e in problems.errors:
            print(f"  ERROR   {e}")
        for w in problems.warnings:
            print(f"  warning {w}")
        return 1

    doc, site = ctx["doc"], ctx["site"]
    out_dir = out_dir or params.parent / f"output_{params.stem}"
    (out_dir / "cli").mkdir(parents=True, exist_ok=True)

    # CLI files (real values)
    placeholders: set[str] = set()
    written = []
    for suffix, template, title, applies in CLI_STAGES:
        if not applies(ctx):
            continue
        unit = ctx["units"][1] if suffix.endswith("secondary") else ctx["units"][0]
        body = env.get_template(template).render(ctx | {"unit": unit})
        header = (f"! {'=' * 72}\n! {unit['hostname']} – {title}\n"
                  f"! Generated {ctx['build']['date']} from {params.name}. Paste section by section and check the output.\n"
                  f"! {'=' * 72}\n")
        path = out_dir / "cli" / f"{unit['hostname']}_{suffix}.txt"
        path.write_text(header + body, encoding="utf-8")
        placeholders.update(PLACEHOLDER_RE.findall(body))
        written.append(path)

    # Guide (secrets masked)
    guide_ctx, real_secrets = masked_copy(ctx)
    guide_ctx["placeholders"] = []
    first_pass = env.get_template("guide.md.j2").render(guide_ctx)
    cli_blocks = "\n".join(re.findall(r"```text\n(.*?)```", first_pass, re.S))
    guide_ctx["placeholders"] = sorted(set(PLACEHOLDER_RE.findall(cli_blocks)))
    markdown = env.get_template("guide.md.j2").render(guide_ctx)
    stem = re.sub(r"[^\w.-]+", "_", f"{doc['customer_short']}_{site['site_code']}_C9800_WLC_Config_Guide_v{doc['doc_version']}")
    md_path = out_dir / f"{stem}.md"
    md_path.write_text(markdown, encoding="utf-8")
    docx_path = out_dir / f"{stem}.docx"
    resource_path = ":".join(str(p) for p in {TEMPLATES, ASSETS, HERE, params.parent})
    pypandoc.convert_file(str(md_path), "docx", format="markdown", outputfile=str(docx_path),
                          extra_args=["--toc", "--toc-depth=2", "--number-sections",
                                      f"--reference-doc={TEMPLATES / 'reference.docx'}",
                                      f"--resource-path={resource_path}"])
    format_docx(docx_path, footer_title=f"{doc['customer']} – {doc['doc_title']}")
    word_note = update_toc_with_word(docx_path) if use_word else \
        "Contents page numbers: open the guide in Word and update the contents (or rebuild with --word)"

    # Report
    lines = [f"Build report – {params.name} – {ctx['build']['date']}", "",
             f"Guide: {docx_path.name}", word_note, "CLI files:"] + [f"  cli/{p.name}" for p in written]
    lines += ["", f"Placeholders still to replace at deployment ({len(placeholders)}):"] + [f"  {p}" for p in sorted(placeholders)]
    if real_secrets:
        lines += ["", "Real secrets found in the workbook (masked in the guide, present in the CLI files – store them securely):"]
        lines += [f"  {s}" for s in real_secrets]
    lines += ["", f"Warnings ({len(problems.warnings)}):"] + [f"  {w}" for w in problems.warnings]
    report = "\n".join(lines) + "\n"
    (out_dir / "BUILD_REPORT.txt").write_text(report, encoding="utf-8")
    print(report)
    print(f"Output folder: {out_dir}")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="command", required=True)
    p_init = sub.add_parser("init", help="create a parameters workbook pre-filled with sample values")
    p_init.add_argument("workbook", type=Path)
    p_build = sub.add_parser("build", help="validate a workbook and generate the guide and CLI")
    p_build.add_argument("workbook", type=Path)
    p_build.add_argument("-o", "--out", type=Path, help="output folder (default: output_<workbook name> next to the workbook)")
    p_build.add_argument("--word", action="store_true",
                         help="macOS: let Microsoft Word lay out the guide and fill in the contents page numbers")
    args = parser.parse_args()
    if args.command == "init":
        init_workbook(args.workbook.expanduser().resolve())
        return 0
    return build(args.workbook.expanduser().resolve(), args.out.expanduser().resolve() if args.out else None, args.word)


if __name__ == "__main__":
    sys.exit(main())
