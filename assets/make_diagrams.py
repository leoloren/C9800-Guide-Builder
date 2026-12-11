# C9800 Guide Builder – https://github.com/leoloren/c9800-guide-builder
# Author: Leo Lorenzo
# Copyright (c) 2026 Leo Lorenzo
# SPDX-License-Identifier: MIT
"""Draw the guide's diagrams (original artwork). Run: uv run --with pillow python assets/make_diagrams.py"""
from __future__ import annotations

import math
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

OUT = Path(__file__).resolve().parent
S = 2  # supersampling factor for smooth edges
SWITCH, WLC, LINK, RP, RMI = "#34495E", "#1F4E79", "#E0A100", "#2E7D32", "#6B7785"
INK, MUTED, PANEL = "#1D2733", "#6B7785", "#D9E1EA"


def font(size, bold=False):
    names = ["Arial Bold.ttf", "Arial.ttf"] if bold else ["Arial.ttf"]
    for name in names:
        for folder in ("/System/Library/Fonts/Supplemental", "/Library/Fonts", "C:/Windows/Fonts"):
            try:
                return ImageFont.truetype(f"{folder}/{name}", size * S)
            except OSError:
                continue
    return ImageFont.load_default()


class Canvas:
    def __init__(self, w, h):
        self.img = Image.new("RGB", (w * S, h * S), "white")
        self.d = ImageDraw.Draw(self.img)

    def save(self, name):
        w, h = self.img.size
        self.img.resize((w // S, h // S), Image.LANCZOS).save(OUT / name, optimize=True)

    def text(self, xy, txt, size=18, fill=INK, bold=False, anchor="mm"):
        self.d.text((xy[0] * S, xy[1] * S), txt, font=font(size, bold), fill=fill, anchor=anchor)

    def line(self, a, b, color=LINK, width=5, dash=None):
        (x1, y1), (x2, y2) = a, b
        if not dash:
            self.d.line([(x1 * S, y1 * S), (x2 * S, y2 * S)], fill=color, width=width * S)
            return
        length = math.hypot(x2 - x1, y2 - y1)
        steps = int(length // (dash * 2)) + 1
        for i in range(steps):
            t1, t2 = i * 2 * dash / length, min((i * 2 + 1) * dash / length, 1)
            if t1 >= 1:
                break
            self.d.line([((x1 + (x2 - x1) * t1) * S, (y1 + (y2 - y1) * t1) * S),
                         ((x1 + (x2 - x1) * t2) * S, (y1 + (y2 - y1) * t2) * S)], fill=color, width=width * S)

    def panel(self, box, title):
        x1, y1, x2, y2 = box
        self.d.rounded_rectangle([x1 * S, y1 * S, x2 * S, y2 * S], radius=14 * S, outline=PANEL, width=2 * S)
        self.text((x1 + 18, y1 + 26), title, 18, bold=True, anchor="lm")

    def switch(self, cx, cy, label, w=230, h=64):
        x1, y1 = cx - w / 2, cy - h / 2
        self.d.rounded_rectangle([x1 * S, y1 * S, (x1 + w) * S, (y1 + h) * S], radius=8 * S, fill=SWITCH)
        for row in range(2):
            for i in range(12):
                px, py = x1 + 18 + i * 14, y1 + 16 + row * 18
                self.d.rectangle([px * S, py * S, (px + 9) * S, (py + 9) * S], fill="#BFC7D1")
        self.d.rectangle([(x1 + w - 44) * S, (y1 + 16) * S, (x1 + w - 16) * S, (y1 + 44) * S], fill="#5D7186")
        self.text((cx, y1 - 18), label, 16, fill=SWITCH, bold=True)

    def wlc(self, cx, cy, label, sub="", w=250, h=54, color=WLC):
        x1, y1 = cx - w / 2, cy - h / 2
        self.d.rounded_rectangle([x1 * S, y1 * S, (x1 + w) * S, (y1 + h) * S], radius=8 * S, fill=color)
        self.d.rectangle([(x1 + 14) * S, (y1 + 14) * S, (x1 + 70) * S, (y1 + h - 14) * S], fill="#2F6FB5")
        for i in range(3):
            px = x1 + 84 + i * 22
            self.d.rectangle([px * S, (y1 + 20) * S, (px + 16) * S, (y1 + 34) * S], fill="#E8F1FC")
        self.text((x1 + w - 14, cy), "C9800", 15, fill="white", bold=True, anchor="rm")
        self.text((cx, y1 + h + 20), label, 16, fill=WLC, bold=True)
        if sub:
            self.text((cx, y1 + h + 40), sub, 14, fill=MUTED)

    def ellipse(self, cx, cy, rx, ry, label="", color=LINK):
        self.d.ellipse([(cx - rx) * S, (cy - ry) * S, (cx + rx) * S, (cy + ry) * S], outline=color, width=3 * S)
        if label:
            self.text((cx + rx + 10, cy), label, 15, fill=color, bold=True, anchor="lm")

    def legend(self, x, y, items):
        for i, (color, dash, label) in enumerate(items):
            yy = y + i * 26
            self.line((x, yy), (x + 46, yy), color, 5, dash)
            self.text((x + 58, yy), label, 14, fill=INK, anchor="lm")


def redundant_core():
    c = Canvas(1600, 640)
    # A: single controller, both links in one port-channel across the core pair
    c.panel((20, 20, 780, 620), "A.  Controller to a redundant core (VSS / StackWise Virtual)")
    c.switch(250, 170, "CORE SWITCH 1")
    c.switch(550, 170, "CORE SWITCH 2")
    c.line((365, 160), (435, 160), SWITCH, 6)
    c.text((400, 140), "ISL", 13, fill=SWITCH, bold=True)
    c.line((360, 470), (250, 202))
    c.line((440, 470), (550, 202))
    c.ellipse(400, 360, 92, 26, "Po1")
    c.wlc(400, 497, "Wireless LAN Controller")
    # B: HA pair, each controller with a port-channel split across both core switches
    c.panel((820, 20, 1580, 620), "B.  HA pair to a redundant core")
    c.switch(1050, 170, "CORE SWITCH 1")
    c.switch(1350, 170, "CORE SWITCH 2")
    c.line((1165, 160), (1235, 160), SWITCH, 6)
    for cx, po, label, sub in ((1040, "Po1", "Active controller", "chassis 1"), (1360, "Po1", "Standby controller", "chassis 2")):
        c.line((cx - 40, 470), (1050, 202))
        c.line((cx + 40, 470), (1350, 202))
        c.wlc(cx, 497, label, sub, w=220)
    c.ellipse(1040, 420, 70, 20)
    c.ellipse(1360, 420, 70, 20)
    c.text((960, 420), "Po1", 15, fill=LINK, bold=True, anchor="rm")
    c.text((1440, 420), "Po1", 15, fill=LINK, bold=True, anchor="lm")
    c.line((1150, 497), (1250, 497), RP, 6)
    c.text((1200, 476), "RP", 14, fill=RP, bold=True)
    c.save("fig_uplink_redundant_core.png")


def single_switch():
    c = Canvas(900, 560)
    c.panel((20, 20, 880, 540), "Controller to a single switch")
    c.switch(450, 160, "SWITCH")
    c.line((420, 192), (420, 400))
    c.line((480, 192), (480, 400))
    c.ellipse(450, 296, 64, 22, "Po1 (even number of links)")
    c.wlc(450, 427, "Wireless LAN Controller")
    c.save("fig_uplink_single_switch.png")


def ha_rmi_rp():
    c = Canvas(1400, 800)
    c.panel((20, 20, 1380, 780), "HA SSO pair with RMI + RP")
    c.d.rounded_rectangle([560 * S, 70 * S, 840 * S, 130 * S], radius=30 * S, fill="#EEF4FC", outline="#B7CCE8", width=2 * S)
    c.text((700, 100), "Default gateway (management VLAN)", 15, fill=WLC, bold=True)
    c.switch(470, 260, "CORE SWITCH 1")
    c.switch(930, 260, "CORE SWITCH 2")
    c.line((585, 250), (815, 250), SWITCH, 6)
    c.line((600, 130), (470, 228), SWITCH, 4)
    c.line((800, 130), (930, 228), SWITCH, 4)
    for cx, label, sub in ((380, "Active controller", "chassis 1 · priority 2"), (1020, "Standby controller", "chassis 2 · priority 1")):
        c.line((cx - 30, 520), (470, 292))
        c.line((cx + 30, 520), (930, 292))
        c.line((cx, 520), (700, 130), RMI, 3, dash=10)
        c.wlc(cx, 547, label, sub, w=230)
    c.line((495, 560), (905, 560), RP, 7)
    c.text((700, 540), "RP – direct cable, back-to-back", 15, fill=RP, bold=True)
    c.legend(70, 680, [(LINK, None, "Uplinks (port-channel per controller)"), (RP, None, "Redundancy port (RP): state sync"),
                       (RMI, 10, "RMI over the management VLAN: peer and gateway checks")])
    c.save("fig_ha_rmi_rp.png")


def macro_micro():
    c = Canvas(1500, 660)
    clients = [(-190, -60), (-120, 120), (60, -180), (170, 40), (-40, 200), (220, -110), (-230, 60), (100, 170),
               (-80, -140), (30, 60), (-20, -40), (60, -20), (-60, 30), (140, -60), (-150, -10)]

    def ap(cx, cy):
        c.d.ellipse([(cx - 16) * S, (cy - 16) * S, (cx + 16) * S, (cy + 16) * S], fill=WLC)
        c.text((cx, cy), "AP", 12, fill="white", bold=True)

    def client(x, y, color=INK):
        c.d.rounded_rectangle([(x - 6) * S, (y - 10) * S, (x + 6) * S, (y + 10) * S], radius=3 * S, fill=color)

    c.panel((20, 20, 740, 640), "Single 5 GHz radio")
    cx, cy = 380, 350
    c.d.ellipse([(cx - 260) * S, (cy - 250) * S, (cx + 260) * S, (cy + 250) * S], fill="#DFF0D8", outline="#8BC48A", width=3 * S)
    for dx, dy in clients:
        client(cx + dx, cy + dy)
    ap(cx, cy)
    c.text((cx, 622), "Slot 1: 5 GHz, 8x8 – one large cell shared by every client", 15, fill=MUTED)

    c.panel((760, 20, 1480, 640), "Dual 5 GHz radios (macro / micro cells)")
    cx = 1120
    c.d.ellipse([(cx - 260) * S, (cy - 250) * S, (cx + 260) * S, (cy + 250) * S], fill="#DFF0D8", outline="#8BC48A", width=3 * S)
    c.d.ellipse([(cx - 120) * S, (cy - 115) * S, (cx + 120) * S, (cy + 115) * S], fill="#FFE9B8", outline=LINK, width=3 * S)
    for dx, dy in clients:
        near = math.hypot(dx, dy) < 105
        client(cx + dx, cy + dy, "#A15C00" if near else INK)
    ap(cx, cy)
    c.text((cx + 175, cy - 205), "Macro cell", 15, fill="#3C7A3B", bold=True)
    c.text((cx, cy + 135), "Micro cell", 15, fill="#A15C00", bold=True)
    c.text((cx, 622), "Slot 1 (4x4) macro + slot 2 (4x4) micro – twice the 5 GHz capacity", 15, fill=MUTED)
    c.save("fig_macro_micro_cell.png")


if __name__ == "__main__":
    redundant_core()
    single_switch()
    ha_rmi_rp()
    macro_micro()
    print("diagrams written to", OUT)
