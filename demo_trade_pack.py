#!/usr/bin/env python3
"""
demo_trade_pack.py  ·  Orbitra demo trade pack generator v2

Builds one fictional trade as twelve filled specimen trade documents (PDF), split into
"Seller uploads" and "Buyer uploads", plus the values to type into "Add a trade" on
orbitra.trade and, if asked, an answer key for one planted problem.
Every party, issuer and number is invented. Every page carries SPECIMEN marks.
No document carries Orbitra branding or Orbitra fields.

Usage (default lane Santos, Brazil to Jebel Ali, UAE):
  python3 demo_trade_pack.py --company "Your Org" --role buying
  python3 demo_trade_pack.py --company "Your Org" --role selling --teammate "Their Org" \
      --goods soybeans --problem surprise --out /mnt/user-data/outputs

Options:
  --company   tester's company name, exactly as in orbitra.trade (required)
  --role      buying or selling (required)
  --teammate  counterparty teammate's organization name; omit for a fictional company
  --goods     coffee | soybeans | corn | pepper  (omit to pick one at random)
  --goods-json  JSON for other raw plant goods, keys: inv_desc, long_desc, short_desc, hs,
                botanical, bags, bag_kg, tare_kg, bag_type, dims_cm [l,w,h], price, region
  --lane-json   JSON for another lane, keys: origin_country, origin_cc, pol, pol_code,
                dest_country, dest_short, dest_cc, pod, pod_code, dest_city, transit_days
                (optional: origin_state, freight_usd)
  --problem   clean | surprise | 1..10  (default clean)
  --today     YYYY-MM-DD (default: system date)
  --etd-days  days from today to shipment (default 4: an active trade about to ship)
  --seed      integer for repeatable runs
  --out       output folder (default ./demo_trade_pack_output)

Requires: Python 3.8+, reportlab. pypdf is optional (extra text checks).
"""
import argparse
import datetime as dt
import io
import json
import os
import random
import sys
import zipfile

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor
from reportlab.lib.utils import simpleSplit
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas as rl_canvas

VERSION = "v2.1"

# ------------------------------------------------------------------ fonts (TTF if present, else PDF core fonts)
FONT_FILES = {
    "LS": "LiberationSans-Regular.ttf", "LSB": "LiberationSans-Bold.ttf", "LSI": "LiberationSans-Italic.ttf",
    "LN": "LiberationSansNarrow-Regular.ttf", "LNB": "LiberationSansNarrow-Bold.ttf",
    "LNI": "LiberationSansNarrow-Italic.ttf",
    "LSe": "LiberationSerif-Regular.ttf", "LSeB": "LiberationSerif-Bold.ttf", "LSeI": "LiberationSerif-Italic.ttf",
    "LM": "LiberationMono-Regular.ttf", "LMB": "LiberationMono-Bold.ttf", "LMI": "LiberationMono-Italic.ttf",
    "DJ": "DejaVuSans.ttf", "DJB": "DejaVuSans-Bold.ttf", "DJI": "DejaVuSans-Oblique.ttf",
}
FALLBACK = {
    "LS": "Helvetica", "LSB": "Helvetica-Bold", "LSI": "Helvetica-Oblique",
    "LN": "Helvetica", "LNB": "Helvetica-Bold", "LNI": "Helvetica-Oblique",
    "LSe": "Times-Roman", "LSeB": "Times-Bold", "LSeI": "Times-Italic",
    "LM": "Courier", "LMB": "Courier-Bold", "LMI": "Courier-Oblique",
    "DJ": "Helvetica", "DJB": "Helvetica-Bold", "DJI": "Helvetica-Oblique",
}
FM = {}


def setup_fonts():
    found = {}
    for root in ("/usr/share/fonts", "/usr/local/share/fonts", os.path.expanduser("~/.fonts")):
        if os.path.isdir(root):
            for d, _, files in os.walk(root):
                for f in files:
                    found.setdefault(f, os.path.join(d, f))
    for key, fname in FONT_FILES.items():
        if os.environ.get("DEMO_PACK_CORE_FONTS"):
            FM[key] = FALLBACK[key]
            continue
        try:
            pdfmetrics.registerFont(TTFont("X" + key, found[fname]))
            FM[key] = "X" + key
        except Exception:
            FM[key] = FALLBACK[key]


setup_fonts()

PAGE_W, PAGE_H = A4
ML = MR = 15 * mm
MT = 13 * mm
MB = 11 * mm
CW = PAGE_W - ML - MR
BLACK = HexColor("#1A1A1A")
GRAY = HexColor("#666666")
LIGHT = HexColor("#9A9A9A")
SPEC_LINE = "SPECIMEN \u00b7 SYNTHETIC TEST DATA \u00b7 NOT A REAL TRADE \u00b7 All names and numbers are illustrative."

STYLES = {
    "seller": dict(f="LS", b="LSB", i="LSI", acc="#5A3E2B", acc2="#3E6B3A", line="#BFB0A3", up=False, head="letterhead"),
    "buyer": dict(f="DJ", b="DJB", i="DJI", acc="#1F3A5F", acc2="#B08D57", line="#AEB8C6", up=False, head="letterhead"),
    "carrier": dict(f="LN", b="LNB", i="LNI", acc="#1B4F9C", acc2="#1B4F9C", line="#1B4F9C", up=True, head="carrier"),
    "chamber": dict(f="LSe", b="LSeB", i="LSeI", acc="#7A1F2B", acc2="#7A1F2B", line="#9C6A72", up=False,
                    head="certificate", frame="double"),
    "customs": dict(f="LM", b="LMB", i="LMI", acc="#222222", acc2="#222222", line="#777777", up=True, head="printout"),
    "halal": dict(f="LS", b="LSB", i="LSI", acc="#1E7B4F", acc2="#1E7B4F", line="#7FB89B", up=False,
                  head="certificate", frame="single"),
    "insurer": dict(f="LSe", b="LSeB", i="LSeI", acc="#23395B", acc2="#23395B", line="#8C9BB0", up=False,
                    head="certificate", frame="single"),
    "nppo": dict(f="LSe", b="LSeB", i="LSeI", acc="#2F5D50", acc2="#2F5D50", line="#7FA398", up=False,
                 head="certificate", frame="single"),
}


class OrigDoc:
    def __init__(self, c, spec, data=None, mode="filled", stretch=0.0):
        self.c, self.spec, self.mode, self.stretch = c, spec, mode, stretch
        self.data = data or {}
        self.st = STYLES[spec["style"]]
        self.acc = HexColor(self.st["acc"])
        self.acc2 = HexColor(self.st["acc2"])
        self.line = HexColor(self.st["line"])
        self.prefix = spec["key"]

    def Y(self, y):
        return PAGE_H - y

    def t(self, x, y, s, font=None, size=8, color=BLACK, anchor="l"):
        c = self.c
        font = font or self.st["f"]
        c.setFillColor(color)
        c.setFont(font, size)
        {"l": c.drawString, "r": c.drawRightString, "c": c.drawCentredString}[anchor](x, y, s)
        return pdfmetrics.stringWidth(s, font, size)

    def lab(self, s):
        return s.upper() if self.st["up"] else s

    def para(self, x, ytop, w, s, size=7.2, font=None, color=BLACK, lead=1.3):
        font = font or self.st["f"]
        yy = ytop - size
        n = 0
        for part in s.split("\n"):
            for ln in simpleSplit(part, font, size, w) or [""]:
                self.t(x, yy, ln, font, size, color)
                yy -= size * lead
                n += 1
        return n * size * lead

    # ---------------- fields
    def field(self, name, x, y, w, h, ml=False, size=None):
        if self.mode == "form":
            self.c.acroForm.textfield(name=f"{self.prefix}_{name}", tooltip=name, value="", x=x, y=y, width=w,
                                      height=h, borderWidth=0, borderColor=None, fillColor=None, textColor=BLACK,
                                      forceBorder=False, fontName="Helvetica", fontSize=size or (7.5 if ml else 8),
                                      fieldFlags="multiline" if ml else "")
            return
        val = self.data.get(name)
        if not val:
            return
        f = self.st["f"]
        fs = size or (7.6 if ml else 8.2)
        if ml:
            lines = []
            for part in str(val).split("\n"):
                lines += simpleSplit(part, f, fs, w - 1) or [""]
            while len(lines) * fs * 1.25 > h + 2 and fs > 5.8:
                fs -= 0.2
                lines = []
                for part in str(val).split("\n"):
                    lines += simpleSplit(part, f, fs, w - 1) or [""]
            yy = y + h - fs - 0.3 * mm
            for ln in lines:
                self.t(x + 0.3 * mm, yy, ln, f, fs)
                yy -= fs * 1.25
            return
        s = str(val)
        while pdfmetrics.stringWidth(s, f, fs) > w - 1 and fs > 6.0:
            fs -= 0.2
        if pdfmetrics.stringWidth(s, f, fs) > w - 1:
            lines = simpleSplit(s, f, 5.8, w - 1)
            yy = y + (h + len(lines) * 5.8 * 1.15) / 2 - 5.8 + 0.4
            for ln in lines:
                self.t(x + 0.3 * mm, yy, ln, f, 5.8)
                yy -= 5.8 * 1.15
            return
        self.t(x + 0.3 * mm, y + (h - fs) / 2 + 0.6, s, f, fs)

    def checkbox(self, name, x, y, label, size=2.8 * mm):
        c = self.c
        if self.mode == "form":
            c.acroForm.checkbox(name=f"{self.prefix}_{name}", tooltip=label, checked=False, x=x, y=y, size=size,
                                buttonStyle="cross" if self.st["up"] else "check", borderColor=self.acc,
                                fillColor=HexColor("#FFFFFF"), textColor=BLACK, borderWidth=0.6, forceBorder=True)
        else:
            c.setStrokeColor(self.acc)
            c.setLineWidth(0.6)
            c.rect(x, y, size, size, stroke=1, fill=0)
            if self.data.get(name):
                c.setStrokeColor(BLACK)
                c.setLineWidth(0.9)
                c.line(x + size * 0.2, y + size * 0.2, x + size * 0.8, y + size * 0.8)
                c.line(x + size * 0.2, y + size * 0.8, x + size * 0.8, y + size * 0.2)
        return size + 1.0 * mm + self.t(x + size + 1.0 * mm, y + 0.6 * mm, label, size=7)

    # ---------------- cells
    def box(self, x, ytop, w, h):
        c = self.c
        c.setStrokeColor(self.line)
        c.setLineWidth(0.5 if self.spec["style"] != "carrier" else 0.6)
        c.rect(x, ytop - h, w, h, stroke=1, fill=0)

    def label(self, x, ytop, s, w):
        f = self.st["b"] if self.st["up"] else self.st["f"]
        size = 5.9
        s = self.lab(s)
        while pdfmetrics.stringWidth(s, f, size) > w - 2.2 * mm and size > 4.8:
            size -= 0.1
        self.t(x + 1.1 * mm, ytop - 2.3 * mm, s, f, size, self.acc if self.st["up"] else GRAY)

    def cell(self, x, ytop, w, h, cd):
        k = cd.get("k", "f")
        if k == "stack":
            tot = sum(s for s, _ in cd["items"])
            yy = ytop
            for s, sub in cd["items"]:
                hh = h * s / tot
                self.cell(x, yy, w, hh, sub)
                yy -= hh
            return
        self.box(x, ytop, w, h)
        if k == "f":
            self.label(x, ytop, cd["l"], w)
            self.field(cd["n"], x + 1.1 * mm, ytop - h + 0.7 * mm, w - 2.2 * mm, h - 3.8 * mm, ml=cd.get("ml", False))
        elif k == "static":
            if cd.get("l"):
                self.label(x, ytop, cd["l"], w)
                top = ytop - 3.2 * mm
            else:
                top = ytop - 1.4 * mm
            self.para(x + 1.1 * mm, top, w - 2.2 * mm, cd["t"], size=cd.get("size", 6.8),
                      font=self.st["i"] if cd.get("ital") else None)
        elif k == "checks":
            self.label(x, ytop, cd["l"], w)
            xx, yy = x + 1.1 * mm, ytop - 3.2 * mm - 3.4 * mm
            for opt, name in cd["opts"]:
                need = 2.8 * mm + 1 * mm + pdfmetrics.stringWidth(opt, self.st["f"], 7) + 3 * mm
                if xx + need > x + w - 1 * mm and xx > x + 1.2 * mm:
                    xx, yy = x + 1.1 * mm, yy - 4.2 * mm
                xx += self.checkbox(name, xx, yy, opt) + 3 * mm
        elif k == "sig":
            self.label(x, ytop, cd["l"], w)
            c = self.c
            c.setStrokeColor(LIGHT)
            c.setLineWidth(0.4)
            c.setDash(1, 1.5)
            c.line(x + 1.1 * mm, ytop - h + 5.5 * mm, x + w - 1.1 * mm, ytop - h + 5.5 * mm)
            c.setDash()
            if self.mode == "filled" and cd.get("n") and self.data.get(cd["n"]):
                self.t(x + 3 * mm, ytop - h + 7.2 * mm, "Signed (specimen)", self.st["i"], 9.5, self.acc)
                self.t(x + 1.1 * mm, ytop - h + 1.8 * mm, self.data[cd["n"]], size=6.8, color=GRAY)
            else:
                self.t(x + 1.1 * mm, ytop - h + 1.8 * mm, cd.get("hint", "Signature, name and title"), size=6,
                       color=LIGHT)
        elif k == "stamp":
            self.label(x, ytop, cd["l"], w)
            if self.mode == "filled" and self.data.get(cd.get("n", "_")):
                self.stamp(x + w / 2, ytop - h / 2 - 1.2 * mm, min(w, h) / 2 - 3.5 * mm, self.data[cd["n"]])

    def stamp(self, cx, cy, r, text):
        c = self.c
        c.saveState()
        c.translate(cx, cy)
        c.rotate(-12)
        c.setStrokeColor(self.acc)
        c.setFillColor(self.acc)
        c.setFillAlpha(0.85)
        c.setLineWidth(1.1)
        c.circle(0, 0, r, stroke=1, fill=0)
        c.setLineWidth(0.5)
        c.circle(0, 0, r - 1.4 * mm, stroke=1, fill=0)
        c.setFont(self.st["b"], 7.5)
        c.drawCentredString(0, 1.2 * mm, "SPECIMEN")
        c.setFont(self.st["f"], 4.8)
        for i, ln in enumerate(simpleSplit(text, self.st["f"], 4.8, 2 * r - 5 * mm)[:3]):
            c.drawCentredString(0, -2.2 * mm - i * 5.6, ln)
        c.restoreState()

    # ---------------- blocks
    def section(self, y, title):
        y += 2.6 * mm
        c = self.c
        if self.spec["style"] == "customs":
            self.t(ML, self.Y(y), title.upper(), self.st["b"], 7.6)
            c.setStrokeColor(GRAY)
            c.setLineWidth(0.4)
            c.line(ML, self.Y(y) - 1.2 * mm, ML + CW, self.Y(y) - 1.2 * mm)
            return y + 2.4 * mm
        self.t(ML, self.Y(y), self.lab(title) if not self.st["up"] else title.upper(), self.st["b"], 7.6, self.acc)
        return y + 1.6 * mm

    def row(self, y, h, cells):
        x = ML
        for cd in cells:
            w = CW * cd["w"]
            self.cell(x, self.Y(y), w, h, cd)
            x += w
        return y + h

    def table(self, y, cols, rows, rh=6.4 * mm, hh=5.6 * mm):
        c = self.c
        x = ML
        if self.spec["style"] != "customs":
            c.setFillColor(self.acc)
            c.setFillAlpha(0.09)
            c.rect(ML, self.Y(y) - hh, CW, hh, stroke=0, fill=1)
            c.setFillAlpha(1)
        for lab, wf, key in cols:
            w = CW * wf
            self.box(x, self.Y(y), w, hh)
            f = self.st["b"]
            lines = simpleSplit(self.lab(lab), f, 5.8, w - 2 * mm)
            yy = self.Y(y) - (hh - len(lines[:2]) * 6.6) / 2 - 4.8
            for ln in lines[:2]:
                self.t(x + 1 * mm, yy, ln, f, 5.8, self.acc)
                yy -= 6.6
            x += w
        y += hh
        for r in range(1, rows + 1):
            x = ML
            for lab, wf, key in cols:
                w = CW * wf
                self.box(x, self.Y(y), w, rh)
                self.field(f"{key}{r}", x + 0.8 * mm, self.Y(y) - rh + 0.5 * mm, w - 1.6 * mm, rh - 1.0 * mm, size=7.2)
                x += w
            y += rh
        return y

    def kv(self, y, pairs, ncols=2, lh=5.6 * mm):
        """Printout style label: value lines."""
        colw = CW / ncols
        f, b = self.st["f"], self.st["b"]
        for i in range(0, len(pairs), ncols):
            for j, (label, name) in enumerate(pairs[i:i + ncols]):
                x = ML + j * colw
                self.t(x, self.Y(y) - 3.6 * mm, label.upper() + ":", b, 6.8, GRAY)
                lw = 44 * mm if ncols == 2 else 60 * mm
                if self.mode == "form":
                    self.field(name, x + lw, self.Y(y) - lh + 0.6 * mm, colw - lw - 2 * mm, lh - 1.2 * mm)
                    self.c.setStrokeColor(LIGHT)
                    self.c.setLineWidth(0.3)
                    self.c.line(x + lw, self.Y(y) - lh + 0.5 * mm, x + colw - 2 * mm, self.Y(y) - lh + 0.5 * mm)
                else:
                    v = str(self.data.get(name, ""))
                    fs = 7.6
                    while pdfmetrics.stringWidth(v, f, fs) > colw - lw - 2 * mm and fs > 5.6:
                        fs -= 0.2
                    self.t(x + lw, self.Y(y) - 3.6 * mm, v, f, fs)
            y += lh
        return y

    def text(self, y, s, size=6.8, ital=False, color=BLACK):
        h = self.para(ML, self.Y(y) - 1 * mm, CW, s, size=size, font=self.st["i"] if ital else None, color=color)
        return y + h + 2 * mm

    # ---------------- page furniture
    def header(self):
        c, s, st = self.c, self.spec, self.st
        top = PAGE_H - MT
        iss = s["issuer"]
        h = st["head"]
        if h == "letterhead":
            r = 7 * mm
            c.setFillColor(self.acc)
            c.circle(ML + r, top - r, r, stroke=0, fill=1)
            self.t(ML + r, top - r - 3.2, iss["mono"], st["b"], 11, HexColor("#FFFFFF"), "c")
            nsz = 12.5
            while pdfmetrics.stringWidth(iss["name"], st["b"], nsz) > CW * 0.5 and nsz > 8.5:
                nsz -= 0.25
            self.t(ML + 2 * r + 3 * mm, top - 5 * mm, iss["name"], st["b"], nsz, self.acc)
            yy = top - 9 * mm
            for ln in iss["lines"]:
                self.t(ML + 2 * r + 3 * mm, yy, ln, size=6.8, color=GRAY)
                yy -= 3.2 * mm
            name_w = 2 * r + 3 * mm + pdfmetrics.stringWidth(iss["name"], st["b"], nsz)
            room = CW - name_w - 6 * mm
            tsz = 15
            while pdfmetrics.stringWidth(s["title"].upper(), st["b"], tsz) > room and tsz > 10:
                tsz -= 0.5
            self.t(ML + CW, top - 6 * mm, s["title"].upper(), st["b"], tsz, self.acc, "r")
            yy = top - 11 * mm
            vw = 36 * mm
            for lab, name in s.get("ref", []):
                if self.mode == "form":
                    self.field(name, ML + CW - vw, yy - 1.4 * mm, vw, 4.6 * mm)
                    self.t(ML + CW - vw - 1.5 * mm, yy, lab, st["f"], 7.4, GRAY, "r")
                else:
                    v = str(self.data.get(name, ""))
                    fs = 7.8
                    while pdfmetrics.stringWidth(v, st["b"], fs) > vw and fs > 6:
                        fs -= 0.2
                    w = pdfmetrics.stringWidth(v, st["b"], fs)
                    self.t(ML + CW, yy, v, st["b"], fs, BLACK, "r")
                    self.t(ML + CW - w - 2 * mm, yy, lab, st["f"], 7.4, GRAY, "r")
                yy -= 3.8 * mm
            ybar = top - 21 * mm
            c.setStrokeColor(self.acc2)
            c.setLineWidth(1.4)
            c.line(ML, ybar, ML + CW, ybar)
            return MT + 23 * mm
        if h == "carrier":
            c.setFillColor(self.acc)
            c.rect(ML, top - 14 * mm, CW, 14 * mm, stroke=0, fill=1)
            c.setStrokeColor(HexColor("#FFFFFF"))
            c.setLineWidth(0.9)
            for k in range(3):
                p = c.beginPath()
                y0 = top - 4.5 * mm - k * 2.4 * mm
                p.moveTo(ML + 4 * mm, y0)
                for q in range(4):
                    p.curveTo(ML + 4 * mm + q * 4 * mm + 1 * mm, y0 + 1.2 * mm, ML + 4 * mm + q * 4 * mm + 3 * mm,
                              y0 - 1.2 * mm, ML + 4 * mm + (q + 1) * 4 * mm, y0)
                c.drawPath(p, stroke=1, fill=0)
            self.t(ML + 24 * mm, top - 7 * mm, iss["name"].upper(), st["b"], 15, HexColor("#FFFFFF"))
            self.t(ML + 24 * mm, top - 11.4 * mm, iss["lines"][0], st["f"], 7, HexColor("#DCE6F5"))
            self.t(ML + CW - 3 * mm, top - 7 * mm, s["title"].upper(), st["b"], 15, HexColor("#FFFFFF"), "r")
            self.t(ML + CW - 3 * mm, top - 11.4 * mm, s.get("subtitle", ""), st["f"], 7, HexColor("#DCE6F5"), "r")
            return MT + 16 * mm
        if h == "certificate":
            self.t(ML + CW / 2, top - 6 * mm, iss["name"], st["b"], 12.5, self.acc, "c")
            yy = top - 10 * mm
            for ln in iss["lines"]:
                self.t(ML + CW / 2, yy, ln, size=6.8, color=GRAY, anchor="c")
                yy -= 3.2 * mm
            yy -= 3 * mm
            self.t(ML + CW / 2, yy - 2 * mm, s["title"].upper(), st["b"], 16, BLACK, "c")
            yy -= 7 * mm
            refs = s.get("ref", [])
            if refs:
                parts = []
                for lab, name in refs:
                    parts.append((lab, name))
                x = ML + CW / 2 - 50 * mm
                for lab, name in parts:
                    w = self.t(x, yy, lab, st["f"], 7.4, GRAY)
                    if self.mode == "form":
                        self.field(name, x + w + 1.5 * mm, yy - 1.4 * mm, 50 * mm - w - 4 * mm, 4.6 * mm)
                    else:
                        self.t(x + w + 1.5 * mm, yy, str(self.data.get(name, "")), st["b"], 7.8)
                    x += 50 * mm
            c.setStrokeColor(self.acc)
            c.setLineWidth(0.8)
            c.line(ML + CW / 2 - 25 * mm, yy - 3 * mm, ML + CW / 2 + 25 * mm, yy - 3 * mm)
            return PAGE_H - (yy - 5 * mm)
        if h == "printout":
            self.t(ML, top - 4 * mm, iss["name"].upper(), st["b"], 10)
            self.t(ML, top - 8 * mm, iss["lines"][0], st["f"], 7.4, GRAY)
            self.t(ML + CW, top - 4 * mm, s["title"].upper(), st["b"], 10, anchor="r")
            stamp_line = self.data.get("printed", "") if self.mode == "filled" else "Printed:"
            self.t(ML + CW, top - 8 * mm, stamp_line, st["f"], 7.4, GRAY, "r")
            c.setStrokeColor(BLACK)
            c.setLineWidth(0.9)
            c.line(ML, top - 10.5 * mm, ML + CW, top - 10.5 * mm)
            c.setLineWidth(0.3)
            c.line(ML, top - 11.3 * mm, ML + CW, top - 11.3 * mm)
            return MT + 13 * mm

    def frame(self):
        fr = self.st.get("frame")
        if not fr:
            return
        c = self.c
        c.setStrokeColor(self.acc)
        c.setLineWidth(1.2)
        c.rect(ML - 5 * mm, MB - 3 * mm, CW + 10 * mm, PAGE_H - MT - MB + 6 * mm, stroke=1, fill=0)
        if fr == "double":
            c.setLineWidth(0.4)
            c.rect(ML - 3.8 * mm, MB - 1.8 * mm, CW + 7.6 * mm, PAGE_H - MT - MB + 3.6 * mm, stroke=1, fill=0)

    def band(self, y):
        h = 4.2 * mm
        c = self.c
        c.setFillColor(HexColor("#EDEDED"))
        c.rect(ML, self.Y(y) - h, CW, h, stroke=0, fill=1)
        self.t(ML + CW / 2, self.Y(y) - h + 1.4 * mm, SPEC_LINE.upper(), FM["LSB"], 5.8, GRAY, "c")
        return y + h + 1.2 * mm

    def footer(self):
        c = self.c
        yb = MB + 4.6 * mm
        c.setStrokeColor(self.line)
        c.setLineWidth(0.4)
        c.line(ML, yb, ML + CW, yb)
        self.t(ML, yb - 3 * mm, self.spec["issuer"]["foot"], size=6.2, color=GRAY)
        self.t(ML + CW, yb - 3 * mm, "Page 1 of 1", size=6.2, color=GRAY, anchor="r")
        self.t(ML, yb - 6 * mm, SPEC_LINE, FM["LS"], 5.6, LIGHT)

    def watermark(self):
        c = self.c
        c.saveState()
        c.translate(PAGE_W / 2, PAGE_H / 2)
        c.rotate(52)
        c.setFillColor(HexColor("#808080"))
        c.setFillAlpha(0.07)
        c.setFont(FM["LSB"], 110)
        c.drawCentredString(0, -38, "SPECIMEN")
        c.restoreState()

    def render(self):
        self.watermark()
        self.frame()
        y = self.header()
        y = self.band(y)
        for item in self.spec["body"]:
            k = item[0]
            if k == "sec":
                y = self.section(y, item[1])
            elif k == "row":
                h = item[1] * (1 + self.stretch) if item[1] >= 12 else item[1]
                y = self.row(y, h * mm, item[2])
            elif k == "table":
                y = self.table(y, item[1], item[2])
            elif k == "kv":
                y = self.kv(y, item[1], item[2] if len(item) > 2 else 2)
            elif k == "text":
                y = self.text(y, item[1], item[2] if len(item) > 2 else 6.8, ital=item[3] if len(item) > 3 else False)
            elif k == "gap":
                y += item[1] * mm
        self.footer()
        self.bottom = y
        return y




# ------------------------------------------------------------------ resolve style fonts
for _s in STYLES.values():
    for _k in ("f", "b", "i"):
        _s[_k] = FM[_s[_k]]

LIMIT = PAGE_H - MB - 9 * mm


def fit(c, spec, data, mode="filled"):
    scratch = rl_canvas.Canvas(io.BytesIO(), pagesize=A4)
    y0 = OrigDoc(scratch, spec, data, mode).render()
    tot = sum(i[1] * mm for i in spec["body"] if i[0] == "row" and i[1] >= 12)
    k = max(0.0, min(0.7, (LIMIT - 3 * mm - y0) / tot)) if tot else 0
    d = OrigDoc(c, spec, data, mode, stretch=k)
    d.render()
    d.y0 = y0
    return d


# ------------------------------------------------------------------ layout helpers
def F(w, l, n, ml=False):
    return {"w": w, "l": l, "n": n, "ml": ml}


def S(w, *items):
    return {"k": "stack", "w": w, "items": [(1, it) for it in items]}


def f1(l, n, ml=False):
    return {"l": l, "n": n, "ml": ml}


def CK(w, l, opts):
    return {"k": "checks", "w": w, "l": l, "opts": opts}


def ST(w, t, l="", size=6.8, ital=False):
    return {"k": "static", "w": w, "l": l, "t": t, "size": size, "ital": ital}


def SIG(w, l, n=None, hint="Signature, name and title"):
    return {"k": "sig", "w": w, "l": l, "n": n, "hint": hint}


def STAMP(w, l, n=None):
    return {"k": "stamp", "w": w, "l": l, "n": n}


# ------------------------------------------------------------------ the twelve document specs
def build_specs(cx):
    I = cx["issuers"]
    br = cx["br_origin"]
    CI = {"key": "INV", "code": "CI", "style": "seller", "issuer": I["seller"], "title": "Commercial Invoice",
          "upload": "Seller", "file": "CI Commercial invoice",
          "ref": [("Invoice No.", "inv_no"), ("Date", "inv_date"), ("Buyer's order", "po_ref")],
          "body": [
              ("row", 22, [F(0.5, "Exporter", "exporter", True), F(0.5, "Buyer and importer", "buyer", True)]),
              ("row", 15, [F(0.5, "Consignee", "consignee", True), F(0.5, "Notify party", "notify", True)]),
              ("row", 9, [F(0.3, "Terms of delivery (Incoterms\u00ae 2020)", "incoterm"),
                          F(0.45, "Terms of payment", "payment"), F(0.25, "Currency", "currency")]),
              ("row", 9, [F(0.25, "Port of loading", "pol"), F(0.25, "Port of discharge", "pod"),
                          F(0.25, "Vessel and voyage", "vessel"), F(0.25, "Country of origin", "origin")]),
              ("row", 9, [F(0.5, "Container and seal", "container"), F(0.25, "Booking reference", "booking"),
                          F(0.25, "Shipping marks", "marks")]),
              ("sec", "Description of goods"),
              ("table", [("Item", 0.05, "it"), ("Description", 0.31, "ds"), ("HS code", 0.09, "hs"),
                         ("Lot", 0.1, "lt"), ("Packages", 0.12, "pk"), ("Quantity", 0.09, "qt"),
                         ("Unit", 0.05, "un"), ("Unit price (USD)", 0.09, "up"), ("Amount (USD)", 0.1, "am")], 4),
              ("row", 9, [F(0.2, "Total packages", "t_pk"), F(0.2, "Total net weight (kg)", "t_net"),
                          F(0.2, "Total gross weight (kg)", "t_gross"), F(0.4, "Total invoice value", "t_total")]),
              ("row", 9, [F(0.55, "Amount in words", "t_words"),
                          F(0.45, "Value breakdown (FOB, freight, insurance)", "breakdown")]),
              ("row", 14, [F(0.5, "Bank details", "bank", True),
                           ST(0.5, "We certify that this invoice is true and correct and that the prices shown are "
                                   "those actually agreed.", "Declaration")]),
              ("row", 20, [SIG(0.45, "For the exporter", "sig"), STAMP(0.25, "Company stamp", "stamp"),
                           F(0.3, "Place and date", "sig_pd")]),
          ]}
    PLM = {"key": "PKL", "code": "PLM", "style": "seller", "issuer": I["seller"], "title": "Packing List",
           "upload": "Seller", "file": "PLM Packing list",
           "ref": [("Packing list No.", "pl_no"), ("Date", "pl_date"), ("Invoice No.", "inv_no")],
           "body": [
               ("row", 22, [F(0.5, "Exporter", "exporter", True), F(0.5, "Buyer and consignee", "buyer", True)]),
               ("row", 9, [F(0.25, "Terms of delivery", "incoterm"), F(0.25, "Port of loading", "pol"),
                           F(0.25, "Port of discharge", "pod"), F(0.25, "Vessel and voyage", "vessel")]),
               ("row", 9, [F(0.25, "Buyer's order", "po_ref"), F(0.25, "Booking reference", "booking"),
                           F(0.25, "Country of origin", "origin"), F(0.25, "Containers", "containers")]),
               ("sec", "Packing details"),
               ("table", [("Container / seal", 0.16, "cs"), ("Marks", 0.08, "mk"), ("Bag numbers", 0.08, "bn"),
                          ("Lot", 0.08, "lt"), ("Description", 0.2, "ds"), ("Packages", 0.08, "pk"),
                          ("Net (kg)", 0.08, "nw"), ("Gross (kg)", 0.08, "gw"),
                          ("Size per package (cm)", 0.09, "dm"), ("Volume (m\u00b3)", 0.07, "vo")], 5),
               ("row", 9, [F(0.2, "Total packages", "t_pk"), F(0.2, "Total net weight (kg)", "t_net"),
                           F(0.2, "Total gross weight (kg)", "t_gross"), F(0.2, "Total volume (m\u00b3)", "t_vol"),
                           F(0.2, "Containers", "t_cont")]),
               ("row", 14, [F(0.55, "Packing materials", "packing", True), F(0.45, "Shipping marks", "marks", True)]),
               ("row", 20, [SIG(0.45, "For the exporter", "sig"), STAMP(0.25, "Company stamp", "stamp"),
                            F(0.3, "Place and date", "sig_pd")]),
           ]}
    SBL = {"key": "BOL", "code": "SBL", "style": "carrier", "issuer": I["carrier"], "title": "Bill of Lading",
           "upload": "Seller", "subtitle": "Port to port shipment", "file": "SBL Bill of lading",
           "body": [
               ("row", 22, [F(0.5, "Shipper", "shipper", True),
                            S(0.5, f1("B/L No.", "bl_no"), f1("Booking No.", "booking"),
                              f1("Export references", "exp_ref"))]),
               ("row", 18, [F(0.5, "Consignee", "consignee", True),
                            S(0.5, f1("Forwarding agent", "fwd"), f1("Point and country of origin", "origin"))]),
               ("row", 18, [F(0.5, "Notify party", "notify", True),
                            F(0.5, "Delivery agent at destination", "agent", True)]),
               ("row", 9, [F(0.25, "Ocean vessel", "vessel"), F(0.12, "Voyage", "voyage"),
                           F(0.21, "Place of receipt", "por"), F(0.21, "Port of loading", "pol"),
                           F(0.21, "Port of discharge", "pod")]),
               ("sec", "Particulars furnished by the shipper"),
               ("row", 30, [F(0.24, "Container, seal, marks", "marks", True),
                            F(0.14, "No. and kind of packages", "pkgs", True),
                            F(0.38, "Description of goods", "goods", True), F(0.12, "Gross weight (kg)", "gross", True),
                            F(0.12, "Measurement (m\u00b3)", "meas", True)]),
               ("row", 9, [F(0.6, "Total number of containers or packages (in words)", "words"),
                           F(0.2, "Place of delivery", "pdel"), F(0.2, "Freight payable at", "fr_at")]),
               ("row", 9, [CK(0.3, "Freight", [("Prepaid", "fr_pp"), ("Collect", "fr_cc")]),
                           F(0.2, "Number of original B/Ls", "originals"),
                           F(0.25, "Place and date of issue", "issue_pd"), F(0.25, "Shipped on board", "sob")]),
               ("row", 11, [ST(1.0, "SHIPPED in apparent good order and condition, unless otherwise stated, on board "
                                    "the vessel named above for carriage to the port of discharge. Weight, measure, "
                                    "marks, numbers, quality, contents and value as declared by the shipper, unknown "
                                    "to the carrier. One original bill of lading, duly endorsed, must be surrendered "
                                    "in exchange for the goods; once one is accomplished, the others stand void. "
                                    "SPECIMEN: illustrative text that creates no contract of carriage.", size=6.2)]),
               ("row", 24, [SIG(0.45, "Signed for the carrier, " + I["carrier"]["name"], "sig"),
                            STAMP(0.25, "Carrier stamp", "stamp"),
                            S(0.3, CK(1, "Signed as", [("Carrier", "as_carrier"), ("Agent for the carrier", "as_agent")]),
                              f1("Laden on board the vessel", "laden"))]),
           ]}
    CO = {"key": "COO", "code": "CO", "style": "chamber", "issuer": I["chamber"], "title": "Certificate of Origin",
          "upload": "Seller", "file": "CO Certificate of origin",
          "ref": [("Certificate No.", "cert_no"), ("Date", "cert_date")],
          "body": [
              ("row", 20, [F(0.5, "1. Exporter", "exporter", True), F(0.5, "2. Consignee", "consignee", True)]),
              ("row", 9, [F(0.5, "3. Means of transport and route", "transport"),
                          F(0.25, "4. Country of origin", "origin"), F(0.25, "5. Country of destination", "dest")]),
              ("sec", "6. Goods"),
              ("table", [("Marks and numbers", 0.15, "mk"), ("Packages and description of goods", 0.37, "ds"),
                         ("HS code", 0.1, "hs"), ("Gross weight (kg)", 0.12, "gw"), ("Net weight (kg)", 0.11, "nw"),
                         ("Invoice No. and date", 0.15, "iv")], 4),
              ("row", 18, [ST(0.45, "The undersigned exporter declares that the details above are correct and that "
                                    "the goods originate in the country shown in box 4.",
                              "7. Declaration by the exporter"),
                           SIG(0.3, "Exporter's signature", "exp_sig"),
                           S(0.25, f1("Place and date", "exp_pd"), f1("Name and title", "exp_name"))]),
              ("row", 26, [F(0.4, "8. Certification by the issuing body", "cert_text", True),
                           SIG(0.3, "Authorized signatory", "cert_sig"),
                           STAMP(0.3, "Seal of the issuing body", "stamp")]),
              ("row", 9, [F(0.5, "Verification code", "ver_code"), F(0.5, "Remarks", "remarks")]),
          ]}
    ED = {"key": "EXD", "code": "ED", "style": "customs", "issuer": I["customs_x"], "title": "Export Declaration",
          "upload": "Seller", "file": "ED Export declaration",
          "body": [
              ("kv", [("Declaration number", "decl_no"),
                      ("Cargo reference (RUC)" if br else "Export reference", "ruc"),
                      ("Registration date", "reg"), ("Status", "status"),
                      ("Shipment confirmed", "clear"), ("Channel", "channel"),
                      ("Customs office", "office"), ("Declaration type", "dtype")]),
              ("sec", "Parties"),
              ("kv", [("Exporter", "exporter"), ("Exporter tax ID", "exp_tax"), ("Declarant", "declarant"),
                      ("Importer", "importer"), ("Country of destination", "dest")], 1),
              ("sec", "Transaction and transport"),
              ("kv", [("Commercial invoice", "inv"), ("Tax invoice (NF-e)" if br else "Tax invoice", "nfe"),
                      ("Incoterm", "incoterm"), ("Currency", "currency"),
                      ("Port of loading", "pol"), ("Port of discharge", "pod"),
                      ("Vessel", "vessel"), ("Container", "container"),
                      ("Mode of transport", "mode"), ("Gross weight (kg)", "gross")]),
              ("sec", "Items"),
              ("table", [("Item", 0.06, "it"), ("Description", 0.3, "ds"), ("Tariff code", 0.12, "hs"),
                         ("Quantity", 0.12, "qt"), ("Net (kg)", 0.1, "nw"), ("Value in sale condition", 0.15, "vc"),
                         ("Value at place of loading", 0.15, "vl")], 3),
              ("gap", 2),
              ("kv", [("Total value in sale condition", "t_vc"), ("Total value at place of loading", "t_vl")], 1),
              ("gap", 2),
              ("text", "Extract for demo. Not an official customs record. Printed for specimen use from a fictional "
                       "system; it proves no export.", 6.8, True),
          ]}
    HC = {"key": "HAL", "code": "HC", "style": "halal", "issuer": I["halal"], "title": "Halal Certificate",
          "upload": "Seller", "file": "HC Halal certificate",
          "ref": [("Certificate No.", "cert_no"), ("Issue date", "issue")],
          "body": [
              ("row", 9, [F(0.4, "Standard or scheme", "standard"), F(0.3, "Valid for", "valid"),
                          F(0.3, "Basis", "basis")]),
              ("row", 18, [F(0.5, "Producer or establishment", "producer", True),
                           F(0.5, "Exporter", "exporter", True)]),
              ("row", 18, [F(0.5, "Consignee and importer", "consignee", True),
                           S(0.5, f1("Country of origin", "origin"), f1("Country of destination", "dest"))]),
              ("row", 9, [F(0.25, "Commercial invoice", "inv"), F(0.25, "Transport document or booking", "tdoc"),
                          F(0.25, "Container and seal", "container"), F(0.25, "Production period", "prod")]),
              ("sec", "Products"),
              ("table", [("Product description", 0.4, "ds"), ("HS code", 0.12, "hs"), ("Lot or batch", 0.16, "lt"),
                         ("Packages", 0.16, "pk"), ("Net weight (kg)", 0.16, "nw")], 3),
              ("row", 16, [F(1.0, "Certification statement", "statement", True)]),
              ("row", 24, [SIG(0.38, "Authorized signatory", "sig"),
                           STAMP(0.27, "Seal of the certification body", "stamp"),
                           S(0.35, f1("Name and title", "sig_name"), f1("Place and date", "sig_pd"))]),
          ]}
    IC = {"key": "INS", "code": "IC", "style": "insurer", "issuer": I["insurer"],
          "title": "Certificate of Marine Cargo Insurance", "upload": "Seller", "file": "IC Insurance certificate",
          "ref": [("Certificate No.", "cert_no"), ("Open cover No.", "policy")],
          "body": [
              ("row", 16, [F(0.5, "Assured", "assured", True),
                           S(0.5, f1("Date of issue", "issue"), f1("Place of issue", "place"),
                             f1("Number of originals", "originals"))]),
              ("row", 9, [F(0.3, "Vessel or conveyance", "vessel"), F(0.35, "From", "from"), F(0.35, "To", "to")]),
              ("row", 9, [F(0.3, "Via or transshipment", "via"), F(0.35, "B/L or booking", "tdoc"),
                          F(0.35, "Invoice No.", "inv")]),
              ("row", 18, [F(0.25, "Marks and numbers", "marks", True),
                           F(0.45, "Subject matter insured", "goods", True),
                           S(0.3, f1("Insured value", "ins_val"), f1("Basis of valuation", "basis"))]),
              ("row", 16, [F(0.6, "Conditions", "conditions", True),
                           S(0.4, f1("Deductible", "excess"), f1("Insured amount in words", "words"))]),
              ("row", 13, [F(0.35, "Claims payable at", "claims_at"),
                           F(0.4, "Survey agent at destination", "surveyor", True),
                           CK(0.25, "Warehouse to warehouse", [("Yes", "w2w_y"), ("No", "w2w_n")])]),
              ("row", 9, [ST(1.0, "SPECIMEN: this certificate is synthetic and provides no insurance cover.",
                             size=6.8, ital=True)]),
              ("row", 22, [SIG(0.38, "For the insurer", "sig"), STAMP(0.24, "Insurer stamp", "stamp"),
                           S(0.38, f1("Endorsement or assignment", "assign"), f1("Countersignature", "counter"))]),
          ]}
    PC = {"key": "PHY", "code": "PC", "style": "nppo", "issuer": I["nppo"], "title": "Phytosanitary Certificate",
          "upload": "Seller", "file": "PC Phytosanitary certificate",
          "ref": [("No.", "cert_no"), ("Date", "issue")],
          "body": [
              ("row", 9, [F(0.5, "Plant protection organization of", "from_org"),
                          F(0.5, "To: plant protection organization(s) of", "to_org")]),
              ("sec", "I. Description of consignment"),
              ("row", 18, [F(0.5, "Name and address of exporter", "exporter", True),
                           F(0.5, "Declared name and address of consignee", "consignee", True)]),
              ("row", 9, [F(0.5, "Number and description of packages", "pkgs"),
                          F(0.5, "Distinguishing marks", "marks")]),
              ("row", 9, [F(0.34, "Place of origin", "origin"), F(0.33, "Declared means of conveyance", "conveyance"),
                          F(0.33, "Declared point of entry", "entry")]),
              ("row", 13, [F(0.6, "Name of produce and quantity declared", "produce", True),
                           F(0.4, "Botanical name of plants", "botanical", True)]),
              ("row", 12, [F(1.0, "Certifying statement", "statement", True)]),
              ("sec", "II. Additional declaration"),
              ("row", 12, [F(1.0, "Additional declaration", "ad", True)]),
              ("sec", "III. Disinfestation and disinfection treatment"),
              ("row", 9, [F(0.15, "Date", "t_date"), F(0.2, "Treatment", "t_type"),
                          F(0.25, "Chemical (active ingredient)", "t_chem"),
                          F(0.2, "Duration and temperature", "t_dur"), F(0.2, "Concentration", "t_conc")]),
              ("row", 9, [F(1.0, "Additional information", "t_info")]),
              ("row", 22, [S(0.3, f1("Place of issue", "place"), f1("Date", "date2"),
                             f1("Name of authorized officer", "officer")),
                           SIG(0.4, "Signature of authorized officer", "sig"),
                           STAMP(0.3, "Stamp of organization", "stamp")]),
          ]}
    PO = {"key": "PUR", "code": "PO", "style": "buyer", "issuer": I["buyer"], "title": "Purchase Order",
          "upload": "Buyer", "file": "PO Purchase order",
          "ref": [("PO No.", "po_no"), ("Date", "po_date"), ("Your quotation", "quote")],
          "body": [
              ("row", 20, [F(0.5, "Supplier", "supplier", True), F(0.5, "Ship to and consignee", "shipto", True)]),
              ("row", 9, [F(0.3, "Terms of delivery (Incoterms\u00ae 2020)", "incoterm"),
                          F(0.5, "Terms of payment", "payment"), F(0.2, "Currency", "currency")]),
              ("row", 12, [F(0.2, "Port of loading", "pol"), F(0.2, "Port of discharge", "pod"),
                           F(0.2, "Latest shipment date", "latest"),
                           CK(0.2, "Partial shipments", [("Allowed", "part_y"), ("Not allowed", "part_n")]),
                           CK(0.2, "Transshipment", [("Allowed", "tran_y"), ("Not allowed", "tran_n")])]),
              ("sec", "Order lines"),
              ("table", [("Item", 0.05, "it"), ("Description and specification", 0.37, "ds"), ("HS code", 0.1, "hs"),
                         ("Quantity", 0.1, "qt"), ("Unit", 0.06, "un"), ("Unit price (USD)", 0.1, "up"),
                         ("Amount (USD)", 0.12, "am"), ("Delivery", 0.1, "dl")], 4),
              ("row", 9, [F(0.3, "Total order value", "t_amount"), F(0.7, "Amount in words", "t_words")]),
              ("sec", "Documents and conditions"),
              ("row", 32, [F(0.5, "Documents required", "docs", True), F(0.25, "Insurance", "insurance", True),
                           F(0.25, "Quality and inspection", "quality", True)]),
              ("row", 13, [F(0.5, "Packing and marking", "packing", True), F(0.5, "Other terms", "other", True)]),
              ("row", 20, [SIG(0.32, "For the buyer", "sig"), S(0.18, f1("Name and title", "b_name"), f1("Date", "b_date")),
                           SIG(0.32, "Accepted by the supplier", "s_sig"),
                           S(0.18, f1("Name and title", "s_name"), f1("Date", "s_date"))]),
          ]}
    DAN = {"key": "ACC", "code": "DAN", "style": "buyer", "issuer": I["buyer"], "title": "Document Acceptance Notice",
           "upload": "Buyer", "file": "DAN Document acceptance notice",
           "ref": [("Notice No.", "notice_no"), ("Date", "notice_date"), ("Collection ref.", "coll_ref")],
           "body": [
               ("row", 18, [F(0.5, "To (collecting bank)", "bank", True), F(0.5, "Drawer (seller)", "drawer", True)]),
               ("row", 9, [F(0.4, "Remitting bank", "remitting"), F(0.2, "Documents presented on", "received"),
                           F(0.2, "Invoice No.", "inv"), F(0.2, "Amount", "amount")]),
               ("sec", "Documents received"),
               ("table", [("No.", 0.05, "no"), ("Document", 0.21, "dc"), ("Issuer", 0.2, "is"), ("Number", 0.18, "nr"),
                          ("Originals", 0.08, "or"), ("Copies", 0.08, "cp"), ("Result", 0.2, "rm")], 8),
               ("sec", "Decision"),
               ("row", 9, [CK(1.0, "We hereby", [("Accept the documents", "dec_acc"),
                                                 ("Accept and waive the discrepancies below", "dec_waive"),
                                                 ("Refuse the documents", "dec_rej")])]),
               ("row", 16, [F(0.55, "Discrepancies or remarks", "disc", True), F(0.45, "Payment and instructions", "instr", True)]),
               ("row", 20, [SIG(0.45, "For the buyer", "sig"), STAMP(0.25, "Company stamp", "stamp"),
                            F(0.3, "Place and date", "sig_pd")]),
           ]}
    IMD = {"key": "IMP", "code": "IMD", "style": "customs", "issuer": I["customs_m"], "title": "Import Declaration",
           "upload": "Buyer", "file": "IMD Import declaration",
           "body": [
               ("kv", [("Declaration number", "decl_no"), ("Declaration type", "dtype"),
                       ("Registration date", "reg"), ("Release date", "rel"),
                       ("Customs office", "office"), ("Inspection", "insp"),
                       ("Payment reference", "pay_ref"), ("Duties and taxes", "duties")]),
               ("sec", "Parties"),
               ("kv", [("Importer", "importer"), (cx["imp_label"], "imp_code"), ("Exporter", "exporter"),
                       ("Clearing agent", "agent")], 1),
               ("sec", "Transport"),
               ("kv", [("Delivery order", "do_no"), ("B/L number", "bl_no"),
                       ("Vessel", "vessel"), ("Arrival date", "arrival"),
                       ("Port of discharge", "pod"), ("Container", "container")]),
               ("sec", "Supporting documents"),
               ("kv", [("Commercial invoice", "inv"), ("Invoice attestation", "mofa"),
                       ("Certificate of origin", "co"), ("Phytosanitary certificate", "phyto"),
                       ("Halal certificate", "halal"), ("Import permit", "permit")]),
               ("sec", "Items"),
               ("table", [("Item", 0.06, "it"), ("Description", 0.26, "ds"), ("HS code", 0.1, "hs"),
                          ("Origin", 0.1, "og"), ("Packages", 0.12, "pk"), ("Net (kg)", 0.1, "nw"),
                          ("Customs value (USD)", 0.14, "cv"), ("Duty", 0.12, "du")], 3),
               ("gap", 2),
               ("kv", [("Total customs value", "t_cv"), ("Total duties and taxes", "t_du")], 1),
               ("gap", 2),
               ("text", "Extract for demo. Not an official customs record. Printed for specimen use from a fictional "
                        "system; it proves no clearance.", 6.8, True),
           ]}
    GRN = {"key": "GRN", "code": "GRN", "style": "buyer", "issuer": I["buyer"], "title": "Goods Receipt Note",
           "upload": "Buyer", "file": "GRN Goods receipt note",
           "ref": [("GRN No.", "grn_no"), ("Date", "grn_date"), ("PO No.", "po_no")],
           "body": [
               ("row", 18, [F(0.5, "Supplier", "supplier", True), F(0.5, "Delivered by (haulier)", "haulier", True)]),
               ("row", 9, [F(0.25, "Warehouse", "warehouse"), F(0.25, "Time of receipt", "time"),
                           F(0.25, "Delivery order No.", "do_no"), F(0.25, "B/L No.", "bl_no")]),
               ("row", 9, [F(0.3, "Container", "container"), F(0.2, "Seal", "seal"),
                           CK(0.25, "Seal intact", [("Yes", "seal_y"), ("No", "seal_n")]),
                           F(0.25, "Invoice No.", "inv")]),
               ("sec", "Goods received"),
               ("table", [("Item", 0.06, "it"), ("Description", 0.26, "ds"), ("Lot", 0.1, "lt"),
                          ("Bags expected", 0.1, "be"), ("Bags received", 0.1, "br"), ("Net kg expected", 0.12, "ne"),
                          ("Net kg received", 0.12, "nr"), ("Condition", 0.14, "cd")], 4),
               ("row", 16, [F(0.6, "Shortage, damage or other exceptions", "exceptions", True),
                            S(0.4, f1("Survey agent and report", "survey"), f1("Insurer notified on", "ins"))]),
               ("row", 9, [CK(0.6, "Outcome", [("Accepted in full", "out_full"),
                                               ("Accepted with exceptions", "out_exc"), ("Rejected", "out_rej")]),
                           F(0.4, "Remark on the delivery receipt", "remark")]),
               ("row", 20, [SIG(0.35, "Received by", "sig"),
                            S(0.3, f1("Name and title", "sig_name"), f1("Date", "sig_date")),
                            SIG(0.35, "Delivered by (driver)", "drv")]),
           ]}
    return [CI, PLM, SBL, CO, ED, HC, IC, PC], [PO, DAN, IMD, GRN]


# ------------------------------------------------------------------ reference data (prices illustrative, not market data)
GOODS = {
    "coffee": dict(inv_desc="Green coffee beans, Arabica, crop {crop}",
                   long_desc="Green coffee beans, Arabica, not roasted, not decaffeinated, crop {crop}",
                   short_desc="Green coffee beans, Arabica, not roasted", hs="0901.11", botanical="Coffea arabica L.",
                   bags=320, bag_kg=60, tare_kg=0.8, bag_type="jute bags", dims_cm=[70, 45, 25], price=6.20,
                   region="Minas Gerais, Brazil"),
    "soybeans": dict(inv_desc="Soybeans, yellow, not for sowing, crop {crop}",
                     long_desc="Soybeans, yellow, whether or not broken, not for sowing, crop {crop}",
                     short_desc="Soybeans, yellow, not for sowing", hs="1201.90", botanical="Glycine max (L.) Merr.",
                     bags=500, bag_kg=50, tare_kg=0.15, bag_type="polypropylene bags", dims_cm=[85, 48, 15],
                     price=0.52, region="Mato Grosso, Brazil"),
    "corn": dict(inv_desc="Yellow corn (maize), not for sowing, crop {crop}",
                 long_desc="Yellow corn (maize), whole grain, not for sowing, crop {crop}",
                 short_desc="Yellow corn (maize), not for sowing", hs="1005.90", botanical="Zea mays L.",
                 bags=500, bag_kg=50, tare_kg=0.15, bag_type="polypropylene bags", dims_cm=[85, 48, 15],
                 price=0.30, region="Paran\u00e1, Brazil"),
    "pepper": dict(inv_desc="Black pepper, whole, dried, crop {crop}",
                   long_desc="Black pepper, whole, dried, neither crushed nor ground, crop {crop}",
                   short_desc="Black pepper, whole, dried", hs="0904.11", botanical="Piper nigrum L.",
                   bags=340, bag_kg=50, tare_kg=0.15, bag_type="polypropylene bags", dims_cm=[90, 50, 20],
                   price=6.80, region="Esp\u00edrito Santo, Brazil"),
}
WRONG_HS = {"0901.11": "0902.30", "1201.90": "1202.42", "1005.90": "1006.30", "0904.11": "0908.31"}
DEFAULT_LANE = dict(origin_country="Brazil", origin_cc="BR", pol="Santos", pol_code="BRSSZ", origin_state="SP",
                    dest_country="United Arab Emirates", dest_short="UAE", dest_cc="AE", pod="Jebel Ali",
                    pod_code="AEJEA", dest_city="Dubai", transit_days=33, freight_usd=2850.0)
PAYLOAD_KG, SPACE_M3, AED_RATE, PREMIUM_RATE = 28000, 33.0, 3.6725, 0.0015
NAMES = {
    "BR": ["Quintavel Agro Exportadora Ltda", "Serravena Comercio de Graos Ltda", "Taquaril Alimentos do Brasil Ltda",
           "Morenzo Agricola Exportadora Ltda"],
    "AE": ["Dunevra Foodstuff Trading LLC", "Sabkhara General Trading LLC", "Qirmiz Gulf Foods LLC",
           "Tamrevo Foodstuff Trading LLC"],
    "XX": ["Calvento Trading Co.", "Norvale Agri Trading Co.", "Brisano Foods Trading Co."],
}
OTHER_NOTIFY = ["Halvoren Logistics LLC", "Ostrava Gulf Distribution LLC", "Kestrine Trading LLC"]
VESSELS = ["MV Sample Star", "MV Sample Horizon", "MV Sample Meridian", "MV Sample Coral"]
OWNER_CODES = ["QXZU", "ZKVU", "XQRU", "JQXU"]
PROBLEMS = {1: "Quantity mismatch", 2: "Price mismatch", 3: "Bank detail change", 4: "Missing document",
            5: "HS code mismatch", 6: "Party mismatch", 7: "Late shipment", 8: "Date order", 9: "Weight anomaly",
            10: "Container check digit"}
PAYMENT = "Documents against payment at sight (URC 522)"


# ------------------------------------------------------------------ small helpers
def iso6346_digit(code10):
    vals, n = {}, 10
    for ch in "ABCDEFGHIJKLMNOPQRSTUVWXYZ":
        if n % 11 == 0:
            n += 1
        vals[ch] = n
        n += 1
    total = 0
    for i, ch in enumerate(code10):
        v = int(ch) if ch.isdigit() else vals[ch]
        total += v * (2 ** i)
    return (total % 11) % 10


def money(x):
    return f"{x:,.2f}"


def kg(x):
    s = f"{x:,.1f}"
    return s[:-2] if s.endswith(".0") else s


ONES = ["zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten", "eleven", "twelve",
        "thirteen", "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen"]
TENS = ["", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"]


def _w999(n):
    out = []
    if n >= 100:
        out.append(ONES[n // 100] + " hundred")
        n %= 100
    if n >= 20:
        out.append(TENS[n // 10] + ("" if n % 10 == 0 else " " + ONES[n % 10]))
    elif n > 0:
        out.append(ONES[n])
    return " ".join(out)


def words_usd(x):
    whole, cents = int(round(x * 100)) // 100, int(round(x * 100)) % 100
    parts = []
    for size, name in ((1_000_000, "million"), (1000, "thousand")):
        if whole >= size:
            parts.append(_w999(whole // size) + " " + name)
            whole %= size
    if whole or not parts:
        parts.append(_w999(whole) if whole else "zero")
    return "US dollars " + " ".join(parts) + f" and {cents:02d}/100"


def initials(name, n=3):
    ws = [w for w in name.replace("&", " ").split() if w[:1].isalnum()]
    stop = {"LTDA", "LLC", "CO.", "CO", "SA", "S.A.", "DE", "DO", "DA", "THE", "AND", "OF"}
    core = [w for w in ws if w.upper() not in stop] or ws
    return "".join(w[0].upper() for w in core[:n]) or "XX"


def fd(d):
    return d.strftime("%d/%m/%Y")


def fc(d):
    return d.strftime("%d %b %Y").upper()


def fh(d):
    return d.strftime("%d %b %Y")


def tonnes(x):
    t = x / 1000
    s = f"{t:.3f}".rstrip("0").rstrip(".")
    return f"{s} tonnes"


# ------------------------------------------------------------------ master record
def build_master(a, rng):
    lane = dict(DEFAULT_LANE)
    if a.lane_json:
        lane.update(json.loads(a.lane_json))
        lane.setdefault("freight_usd", 2850.0)
        if "origin_state" not in json.loads(a.lane_json):
            lane["origin_state"] = ""
    if a.goods_json:
        g = dict(json.loads(a.goods_json))
        g.setdefault("region", lane["origin_country"])
    else:
        key = a.goods or rng.choice(list(GOODS))
        if key not in GOODS:
            sys.exit(f"Unknown goods '{key}'. Use one of {', '.join(GOODS)} or --goods-json.")
        g = dict(GOODS[key])
        if lane["origin_country"] != "Brazil":
            g["region"] = lane["origin_country"]
    br = lane["origin_country"].strip().lower() == "brazil"
    ae = lane["dest_cc"].upper() == "AE"

    today = dt.date.fromisoformat(a.today) if a.today else dt.date.today()
    T = int(lane["transit_days"])
    D = today + dt.timedelta(days=int(a.etd_days))
    dd = lambda n: D + dt.timedelta(days=n)
    ETA = dd(T)
    dates = dict(PO=dd(-30), ACCEPT=dd(-29), LATEST=dd(7), CI=dd(-7), PC_INSP=dd(-5), CERT=dd(-4), ED_REG=dd(-1),
                 BL=D, ED_CONF=dd(1), PRESENTED=dd(14), DAN=dd(15), ETA=ETA, IMD=ETA + dt.timedelta(days=1),
                 REL=ETA + dt.timedelta(days=2), GRN=ETA + dt.timedelta(days=3), TODAY=today)
    crop = (D.year if D.month >= 6 else D.year - 1)
    for k in ("inv_desc", "long_desc"):
        g[k] = g[k].replace("{crop}", str(crop))

    # parties
    role = a.role.lower()
    tester_is_buyer = role.startswith("buy")
    cp_cc = lane["origin_cc"] if tester_is_buyer else lane["dest_cc"]
    cp_name = a.teammate.strip() if a.teammate else rng.choice(NAMES.get(cp_cc.upper(), NAMES["XX"]))
    seller_name = cp_name if tester_is_buyer else a.company.strip()
    buyer_name = a.company.strip() if tester_is_buyer else cp_name
    o_city, o_state = lane["pol"], lane.get("origin_state", "")
    if br:
        s_line = f"Rua Exemplo {rng.randint(100, 900)}, {o_city}{', ' + o_state if o_state else ''}, Brazil"
        s_tax_label = "CNPJ"
    else:
        s_line = f"{rng.randint(10, 99)} Example Road, {o_city}, {lane['origin_country']}"
        s_tax_label = "Tax ID"
    if ae:
        b_line = f"PO Box 00000, {lane['dest_city']}, United Arab Emirates"
        b_tax_label = "Importer code"
    else:
        b_line = f"{rng.randint(10, 99)} Example Avenue, {lane['dest_city']}, {lane['dest_country']}"
        b_tax_label = "Importer ID"
    num = lambda k: "".join(str(rng.randint(0, 9)) for _ in range(k))
    seller = dict(name=seller_name, line=s_line, tax_label=s_tax_label,
                  tax=f"SPEC-{lane['origin_cc'].upper()}-{num(6)}", city=o_city, country=lane["origin_country"],
                  signer="Ana Exemplo, Export Manager", mono=initials(seller_name, 2))
    buyer = dict(name=buyer_name, line=b_line, tax_label=b_tax_label,
                 tax=f"SPEC-{lane['dest_cc'].upper()}-{num(6)}", city=lane["dest_city"],
                 country=lane["dest_country"], signer="Omar Exemplo, Purchasing Manager",
                 mono=initials(buyer_name, 2))
    for p, mail in ((seller, "export"), (buyer, "imports")):
        p["addr"] = f"{p['name']}\n{p['line']}\n{p['tax_label']} {p['tax']}"
        p["email"] = f"{mail}@example.com"

    # quantities and values
    bags, bag_kg, tare = int(g["bags"]), float(g["bag_kg"]), float(g["tare_kg"])
    net = bags * bag_kg
    gross = round(net + bags * tare, 3)
    l, w, h = g["dims_cm"]
    vol = round(bags * l * w * h / 1_000_000, 3)
    price = float(g["price"])
    total = round(net * price, 2)
    insured = round(total * 1.10, 2)
    premium = round(insured * PREMIUM_RATE, 2)
    freight = float(lane["freight_usd"])
    fob = round(total - freight - premium, 2)

    owner = rng.choice(OWNER_CODES)
    serial = num(6)
    cd = iso6346_digit(owner + serial)
    bi, si = initials(buyer_name), initials(seller_name)
    yr = D.year
    m = dict(
        lane=lane, goods=g, br=br, ae=ae, dates=dates, seller=seller, buyer=buyer, crop=crop,
        tester_is_buyer=tester_is_buyer, teammate=bool(a.teammate), tester=a.company.strip(), counterparty=cp_name,
        bags=bags, net=net, gross=gross, vol=vol, price=price, total=total, insured=insured, premium=premium,
        freight=freight, fob=fob, aed=round(total * AED_RATE, 2),
        owner=owner, serial=serial, cdigit=cd, cont=f"{owner} {serial} {cd}", cont_c=f"{owner}{serial}{cd}",
        seal=f"SPEC {num(6)}", vessel=rng.choice(VESSELS), voyage=f"{rng.randint(1, 9)}{num(2)}E",
        mark=f"{si}-01", lot=f"SPEC-L{D.strftime('%y%m')}",
        po_no=f"{bi}/PO/{dates['PO'].year}/{rng.randint(10, 99):03d}", quote=f"SPEC-QUO-{num(4)}",
        inv_no=f"{rng.randint(100, 999):04d}/{dates['CI'].year}", booking=f"SPEC-BKG-{num(5)}",
        bl_no=f"SPEC-SOL-{str(yr)[2:]}{num(4)}", co_no=f"SPEC-CO-{num(5)}", hc_no=f"SPEC-HAL-{num(6)}",
        ic_no=f"SPEC-INS-{num(6)}", pc_no=f"SPEC-PHY-{num(6)}",
        ed_no=(f"SPEC-DUE-{num(6)}" if br else f"SPEC-EXD-{num(6)}"), ruc=f"SPEC-{'RUC' if br else 'EXR'}-{num(6)}",
        nfe=(f"SPEC-NFE-{num(6)}" if br else "Not applicable"), coll=f"SPEC-COL-{num(4)}",
        dan_no=f"{bi}/ACC/{dates['DAN'].year}/{rng.randint(1, 99):03d}",
        grn_no=f"{bi}/GRN/{dates['GRN'].year}/{rng.randint(1, 99):03d}",
        imd_no=(f"SPEC-AEDEC-{num(6)}" if ae else f"SPEC-IMD-{num(6)}"), do_no=f"SPEC-DO-{num(6)}",
        att=(f"SPEC-ATT-{num(6)}" if ae else "Not applicable"), pay_ref=f"SPEC-PAY-{num(6)}",
        seller_bank=f"Sample Bank SA (fictional), {o_city}" if br else f"Sample Bank (fictional), {o_city}",
        buyer_bank=f"Sample Gulf Bank (fictional), {lane['dest_city']}" if ae else
        f"Sample Bank (fictional), {lane['dest_city']}",
        seller_acct=f"SPEC-ACCT-{num(7)}",
        halal_city=("S\u00e3o Paulo" if br else o_city), ins_city=("S\u00e3o Paulo" if br else o_city),
        producer=("Fazenda Exemplo" if br else "Example Farm"),
        street=("Avenida Exemplo" if br else "Example Street"),
    )
    return m


def issuers(m):
    s, b, ln = m["seller"], m["buyer"], m["lane"]
    oc, dc = ln["origin_country"], ln["dest_country"]
    return dict(
        seller=dict(name=s["name"], mono=s["mono"], lines=[s["line"], f"{s['tax_label']} {s['tax']} \u00b7 {s['email']}"],
                    foot=f"{s['name']} \u00b7 {s['city']}, {oc} \u00b7 specimen document"),
        buyer=dict(name=b["name"], mono=b["mono"], lines=[b["line"], f"{b['tax_label']} {b['tax']} \u00b7 {b['email']}"],
                   foot=f"{b['name']} \u00b7 {b['city']}, {dc} \u00b7 specimen document"),
        carrier=dict(name="Sample Ocean Line (fictional)", lines=[f"Fictional carrier for specimen documents \u00b7 {ln['pol']}, {oc}"],
                     foot="Sample Ocean Line (fictional) \u00b7 carriage subject to the carrier's standard conditions (specimen)"),
        chamber=dict(name="Sample Chamber of Commerce (fictional)",
                     lines=[f"{m['street']} 200, {ln['pol']}, {oc} \u00b7 certificates@example.com"],
                     foot=f"Sample Chamber of Commerce (fictional) \u00b7 {ln['pol']}, {oc}"),
        customs_x=dict(name="Sample Export Customs System (fictional)",
                       lines=[f"{oc} \u00b7 export declaration extract for specimen use"],
                       foot="Extract from a fictional customs system \u00b7 not an official record"),
        halal=dict(name="Sample Halal Certification Body (fictional)",
                   lines=[f"{m['street']} 300, {m['halal_city']}, {oc} \u00b7 halal@example.com",
                          f"Recognition reference SPEC-{ln['dest_cc'].upper()}-000777"],
                   foot=f"Sample Halal Certification Body (fictional) \u00b7 {m['halal_city']}, {oc}"),
        insurer=dict(name="Sample Marine Insurance (fictional)",
                     lines=[f"{m['street']} 400, {m['ins_city']}, {oc} \u00b7 cargo@example.com"],
                     foot=f"Sample Marine Insurance (fictional) \u00b7 {m['ins_city']}, {oc}"),
        nppo=dict(name="Sample Plant Health Office (fictional)",
                  lines=[f"Fictional plant health office, {oc} \u00b7 specimen use only"],
                  foot=f"Sample Plant Health Office (fictional) \u00b7 {ln['pol']}, {oc}"),
        customs_m=dict(name="Sample Import Customs (fictional)",
                       lines=[f"{dc} \u00b7 import declaration extract for specimen use"],
                       foot="Extract from a fictional customs system \u00b7 not an official record"),
    )


# ------------------------------------------------------------------ document data
def build_data(m):
    s, b, ln, g, D = m["seller"], m["buyer"], m["lane"], m["goods"], m["dates"]
    POL = f"{ln['pol']}, {ln['origin_country']} ({ln['pol_code']})"
    POD = f"{ln['pod']}, {ln['dest_short']} ({ln['pod_code']})"
    VES = f"{m['vessel']}, voyage {m['voyage']}"
    cif = f"CIF {ln['pod']}"
    bt = g["bag_type"]
    l, w, h = g["dims_cm"]
    up = lambda x: x.upper()
    ed_label = "DU-E" if m["br"] else "EXPORT DECL."
    t = m["total"]
    data = {}
    data["INV"] = {
        "inv_no": m["inv_no"], "inv_date": fd(D["CI"]), "po_ref": m["po_no"],
        "exporter": s["addr"], "buyer": b["addr"], "consignee": "To order of shipper", "notify": b["addr"],
        "incoterm": cif, "payment": PAYMENT, "currency": "USD", "pol": POL, "pod": POD, "vessel": VES,
        "origin": ln["origin_country"], "container": f"{m['cont']} (20 ft dry), seal {m['seal']}",
        "booking": m["booking"], "marks": m["mark"],
        "it1": "1", "ds1": g["inv_desc"], "hs1": g["hs"], "lt1": m["lot"], "pk1": f"{m['bags']} {bt}",
        "qt1": kg(m["net"]), "un1": "kg", "up1": f"{m['price']:.2f}", "am1": money(t),
        "t_pk": f"{m['bags']} bags", "t_net": kg(m["net"]), "t_gross": kg(m["gross"]),
        "t_total": f"USD {money(t)} {cif}", "t_words": words_usd(t),
        "breakdown": f"FOB {money(m['fob'])} + freight {money(m['freight'])} + insurance {money(m['premium'])}",
        "bank": f"{m['seller_bank']}\nAccount {m['seller_acct']} (USD)",
        "sig": s["signer"], "stamp": s["name"], "sig_pd": f"{s['city']}, {fd(D['CI'])}",
    }
    data["PKL"] = {
        "pl_no": "PL " + m["inv_no"], "pl_date": fd(D["CI"]), "inv_no": m["inv_no"],
        "exporter": s["addr"], "buyer": b["addr"], "incoterm": cif, "pol": POL, "pod": POD, "vessel": VES,
        "po_ref": m["po_no"], "booking": m["booking"], "origin": ln["origin_country"], "containers": "1 x 20 ft dry",
        "cs1": f"{m['cont']} / {m['seal']}", "mk1": m["mark"], "bn1": f"1 to {m['bags']}", "lt1": m["lot"],
        "ds1": f"{g['short_desc']}, HS {g['hs']}", "pk1": str(m["bags"]), "nw1": kg(m["net"]),
        "gw1": kg(m["gross"]), "dm1": f"{l} x {w} x {h}", "vo1": f"{m['vol']:.1f}",
        "t_pk": f"{m['bags']} {bt}", "t_net": kg(m["net"]), "t_gross": kg(m["gross"]), "t_vol": f"{m['vol']:.1f}",
        "t_cont": "1 x 20 ft dry",
        "packing": f"New {bt}, {g['bag_kg']:g} kg net each, tare {g['tare_kg']:g} kg per bag. No wood packaging used.",
        "marks": f"{m['mark']}\n{ln['pol']} to {ln['pod']}\nBag number 1 to {m['bags']}",
        "sig": s["signer"], "stamp": s["name"], "sig_pd": f"{s['city']}, {fd(D['CI'])}",
    }
    data["BOL"] = {
        "shipper": up(s["addr"]), "bl_no": m["bl_no"], "booking": m["booking"],
        "exp_ref": f"INV {m['inv_no']} / {ed_label} {m['ed_no']}", "consignee": "TO ORDER OF SHIPPER",
        "fwd": "NOT APPLICABLE", "origin": up(f"{ln['pol']}, {ln['origin_country']}"), "notify": up(b["addr"]),
        "agent": f"SAMPLE OCEAN LINE AGENCY (FICTIONAL)\n{up(ln['pod'])}, {up(ln['dest_short'])}",
        "vessel": up(m["vessel"]), "voyage": m["voyage"], "por": up(ln["pol"]),
        "pol": up(f"{ln['pol']}, {ln['origin_country']}"), "pod": up(f"{ln['pod']}, {ln['dest_short']}"),
        "marks": f"{m['mark']}\n{m['cont']}\n20 FT DRY\nSEAL {m['seal']}", "pkgs": up(f"{m['bags']} {bt}"),
        "goods": f"SHIPPER'S LOAD, STOW AND COUNT\n1 X 20' CONTAINER SAID TO CONTAIN:\n{up(g['long_desc'])}\n"
                 f"HS {g['hs']}\nNET WEIGHT {kg(m['net'])} KG\nFREIGHT PREPAID",
        "gross": f"{m['gross']:,.3f}", "meas": f"{m['vol']:.3f}", "words": "ONE (1) CONTAINER ONLY",
        "pdel": up(ln["pod"]), "fr_at": up(ln["pol"]), "fr_pp": True, "originals": "3 (THREE)",
        "issue_pd": f"{up(ln['pol'])}, {fc(D['BL'])}", "sob": fc(D["BL"]), "sig": "As carrier (specimen)",
        "stamp": f"Sample Ocean Line (fictional) {ln['pol']}", "as_carrier": True,
        "laden": f"{fc(D['BL'])}, {up(m['vessel'])}, {up(ln['pol'])}",
    }
    data["COO"] = {
        "cert_no": m["co_no"], "cert_date": fd(D["CERT"]), "exporter": s["addr"], "consignee": b["addr"],
        "transport": f"By sea, {VES}, {ln['pol']} to {ln['pod']}", "origin": ln["origin_country"],
        "dest": ln["dest_country"], "mk1": m["mark"], "ds1": f"{m['bags']} {bt}; {g['short_desc']}", "hs1": g["hs"],
        "gw1": kg(m["gross"]), "nw1": kg(m["net"]), "iv1": f"{m['inv_no']}, {fd(D['CI'])}",
        "exp_sig": s["signer"], "exp_pd": f"{s['city']}, {fd(D['CERT'])}", "exp_name": s["signer"],
        "cert_text": "Sample text only. No certification took place.", "cert_sig": "Certification officer (specimen)",
        "stamp": "Sample Chamber of Commerce (fictional)", "ver_code": "SPEC-VERIFY-" + m["co_no"][-5:],
        "remarks": "Non preferential origin",
    }
    data["EXD"] = {
        "printed": f"Printed {fd(D['ED_CONF'])} 10:14", "decl_no": m["ed_no"], "ruc": m["ruc"],
        "reg": fd(D["ED_REG"]), "status": "SHIPMENT CONFIRMED", "clear": fd(D["ED_CONF"]), "channel": "GREEN",
        "office": f"PORT OF {up(ln['pol'])}", "dtype": "NORMAL EXPORT",
        "exporter": up(f"{s['name']}, {s['city']}"), "exp_tax": s["tax"],
        "declarant": "SAMPLE CUSTOMS BROKERS (FICTIONAL)", "importer": up(f"{b['name']}, {b['city']}, {b['country']}"),
        "dest": up(ln["dest_country"]), "inv": m["inv_no"], "nfe": m["nfe"], "incoterm": "CIF", "currency": "USD",
        "pol": f"{up(ln['pol'])} ({ln['pol_code']})", "pod": f"{up(ln['pod'])} ({ln['pod_code']})",
        "vessel": f"{up(m['vessel'])} {m['voyage']}", "container": m["cont_c"], "mode": "SEA",
        "gross": f"{m['gross']:,.3f}", "it1": "001", "ds1": up(g["short_desc"]), "hs1": g["hs"],
        "qt1": f"{kg(m['net'])} KG", "nw1": f"{m['net']:,.3f}", "vc1": money(t), "vl1": money(m["fob"]),
        "t_vc": f"USD {money(t)}", "t_vl": f"USD {money(m['fob'])}",
    }
    data["HAL"] = {
        "cert_no": m["hc_no"], "issue": fd(D["CERT"]), "standard": "As stated by the certification body (specimen)",
        "valid": "This consignment only", "basis": "Buyer's purchase order requirement",
        "producer": f"{m['producer']}\n{g['region']}\nApproval SPEC-{ln['origin_cc'].upper()}-000555",
        "exporter": s["addr"], "consignee": b["addr"], "origin": ln["origin_country"], "dest": ln["dest_country"],
        "inv": m["inv_no"], "tdoc": f"Booking {m['booking']}", "container": f"{m['cont']}, seal {m['seal']}",
        "prod": f"Crop {m['crop']}", "ds1": g["short_desc"], "hs1": g["hs"], "lt1": m["lot"],
        "pk1": f"{m['bags']} {bt}", "nw1": kg(m["net"]),
        "statement": "Sample text only. No certification took place.", "sig": "Halal officer (specimen)",
        "stamp": "Sample Halal Certification Body (fictional)", "sig_name": "Halal officer (specimen)",
        "sig_pd": f"{m['halal_city']}, {fd(D['CERT'])}",
    }
    data["INS"] = {
        "cert_no": m["ic_no"], "policy": f"SPEC-OC-{D['CERT'].strftime('%Y-%m')}",
        "assured": f"{s['name']}\n{s['line']}", "issue": fd(D["CERT"]),
        "place": f"{m['ins_city']}, {ln['origin_country']}", "originals": "2 (two)", "vessel": VES,
        "from": f"Seller's warehouse, {s['city']}, {ln['origin_country']}",
        "to": f"Buyer's warehouse, {b['city']}, {ln['dest_short']}", "via": "Direct, no transshipment",
        "tdoc": f"Booking {m['booking']}", "inv": m["inv_no"], "marks": f"{m['mark']}\n{m['cont']}",
        "goods": f"{m['bags']} {bt} of {g['long_desc'][0].lower() + g['long_desc'][1:]}",
        "ins_val": f"USD {money(m['insured'])}", "basis": "110% of CIF invoice value",
        "conditions": "Institute Cargo Clauses (A) 1/1/2009\nInstitute War Clauses (Cargo) 1/1/2009\n"
                      "Institute Strikes Clauses (Cargo) 1/1/2009",
        "excess": "Per open cover (specimen)", "words": words_usd(m["insured"]),
        "claims_at": f"{b['city']}, {ln['dest_short']}, in USD",
        "surveyor": f"Sample Survey Services (fictional), {b['city']}\nsurvey@example.com", "w2w_y": True,
        "sig": "Authorized agent (specimen)", "stamp": "Sample Marine Insurance (fictional)",
        "assign": "Endorsed in blank by the assured", "counter": "Not required",
    }
    data["PHY"] = {
        "cert_no": m["pc_no"], "issue": fd(D["CERT"]),
        "from_org": f"Sample Plant Health Office (fictional), {ln['origin_country']}", "to_org": ln["dest_country"],
        "exporter": s["addr"], "consignee": b["addr"], "pkgs": f"{m['bags']} {bt}", "marks": m["mark"],
        "origin": g["region"], "conveyance": f"Sea, {m['vessel']} {m['voyage']}",
        "entry": f"{ln['pod']}, {ln['dest_short']}",
        "produce": f"{g['short_desc']}\n{m['bags']} {bt}, {kg(m['net'])} kg net", "botanical": g["botanical"],
        "statement": "Sample text only. No inspection took place.", "ad": "None declared (specimen).",
        "t_info": f"Consignment inspected on {fd(D['PC_INSP'])} (specimen). No treatment declared.",
        "place": f"{ln['pol']}, {ln['origin_country']}", "date2": fd(D["CERT"]),
        "officer": "Authorized officer (specimen)", "sig": "Authorized officer (specimen)",
        "stamp": "Sample Plant Health Office (fictional)",
    }
    data["PUR"] = {
        "po_no": m["po_no"], "po_date": fd(D["PO"]), "quote": m["quote"], "supplier": s["addr"], "shipto": b["addr"],
        "incoterm": cif, "payment": PAYMENT, "currency": "USD", "pol": f"{ln['pol']}, {ln['origin_country']}",
        "pod": f"{ln['pod']}, {ln['dest_short']}", "latest": fd(D["LATEST"]), "part_n": True, "tran_y": True,
        "it1": "1", "ds1": f"{g['inv_desc']}, {g['bag_kg']:g} kg bags", "hs1": g["hs"], "qt1": kg(m["net"]),
        "un1": "kg", "up1": f"{m['price']:.2f}", "am1": money(t), "dl1": f"By {fd(D['LATEST'])}",
        "t_amount": f"USD {money(t)}", "t_words": words_usd(t),
        "docs": "Commercial invoice, 3 originals\nPacking list, 2 originals\n"
                "Full set clean on board B/L, to order of shipper, notify buyer\n"
                "Certificate of origin, 1 original and 1 copy\nPhytosanitary certificate, 1 original\n"
                "Halal certificate, 1 original\nInsurance certificate, 2 originals\nCopy of export declaration",
        "insurance": "Seller insures: Institute Cargo Clauses (A), war and strikes, 110% of CIF value, "
                     "warehouse to warehouse",
        "quality": "Sound, dry, free of live insects. Buyer may inspect on arrival; claims within 15 days.",
        "packing": f"New {g['bag_kg']:g} kg {bt}. Mark {m['mark']}, {ln['pol']} to {ln['pod']}, bag number.",
        "other": f"Halal certificate required by the buyer's customers.\nSeller's bank account on file: "
                 f"{m['seller_acct']}.",
        "sig": b["signer"], "b_name": b["signer"], "b_date": fd(D["PO"]), "s_sig": s["signer"],
        "s_name": s["signer"], "s_date": fd(D["ACCEPT"]),
    }
    rows = [("Commercial invoice", "Seller", m["inv_no"], "3", "0", "In order"),
            ("Packing list", "Seller", "PL " + m["inv_no"], "2", "0", "In order"),
            ("Bill of lading", "Sample Ocean Line", m["bl_no"], "3", "0", "Full set, blank endorsed"),
            ("Certificate of origin", "Sample Chamber", m["co_no"], "1", "1", "In order"),
            ("Phytosanitary certificate", "Sample Plant Health", m["pc_no"], "1", "0", "In order"),
            ("Halal certificate", "Sample Halal Body", m["hc_no"], "1", "0", "In order"),
            ("Insurance certificate", "Sample Marine Insurance", m["ic_no"], "2", "0", "Endorsed in blank"),
            ("Export declaration", "Export customs", m["ed_no"], "0", "1", "Copy, as agreed")]
    acc = {
        "notice_no": m["dan_no"], "notice_date": fd(D["DAN"]), "coll_ref": m["coll"],
        "bank": f"{m['buyer_bank']}\nTrade Services, {b['city']}, {b['country']}",
        "drawer": f"{s['name']}\n{s['city']}, {ln['origin_country']}", "remitting": m["seller_bank"],
        "received": fd(D["PRESENTED"]), "inv": m["inv_no"], "amount": f"USD {money(t)}", "dec_acc": True,
        "disc": f"None. Documents comply with order {m['po_no']}.",
        "instr": f"Pay USD {money(t)} at sight from our account and release the documents to us. "
                 f"Payment authorized on {fd(D['DAN'])}.",
        "sig": b["signer"], "stamp": b["name"], "sig_pd": f"{b['city']}, {fd(D['DAN'])}",
    }
    for i, r in enumerate(rows, 1):
        for k, v in zip(("dc", "is", "nr", "or", "cp", "rm"), r):
            acc[f"{k}{i}"] = v
        acc[f"no{i}"] = str(i)
    data["ACC"] = acc
    data["GRN"] = {
        "grn_no": m["grn_no"], "grn_date": fd(D["GRN"]), "po_no": m["po_no"],
        "supplier": f"{s['name']}\n{s['city']}, {ln['origin_country']}",
        "haulier": "Sample Haulage LLC (fictional)\nDriver: specimen", "warehouse": f"Main warehouse, {b['city']}",
        "time": f"{fd(D['GRN'])} 10:30", "do_no": m["do_no"], "bl_no": m["bl_no"], "container": m["cont"],
        "seal": m["seal"], "seal_y": True, "inv": m["inv_no"], "it1": "1", "ds1": g["short_desc"], "lt1": m["lot"],
        "be1": str(m["bags"]), "br1": str(m["bags"]), "ne1": kg(m["net"]), "nr1": kg(m["net"]), "cd1": "Good",
        "exceptions": "None.", "survey": "Not required", "ins": "Not required", "out_full": True,
        "remark": "Received in good order", "sig": "Store Supervisor (specimen)",
        "sig_name": "Store Supervisor (specimen)", "sig_date": fd(D["GRN"]), "drv": "Driver (specimen)",
    }
    data["IMP"] = {
        "printed": f"Printed {fd(D['REL'])} 14:02", "decl_no": m["imd_no"], "dtype": "IMPORT FOR LOCAL MARKET",
        "reg": fd(D["IMD"]), "rel": fd(D["REL"]), "office": f"{up(ln['pod'])} PORT",
        "insp": "RELEASED WITHOUT INSPECTION", "pay_ref": m["pay_ref"], "duties": "NOT CALCULATED (DEMO)",
        "importer": up(f"{b['name']}, {b['city']}"), "imp_code": b["tax"],
        "exporter": up(f"{s['name']}, {s['city']}, {ln['origin_country']}"),
        "agent": "SAMPLE CLEARING SERVICES (FICTIONAL)", "do_no": m["do_no"], "bl_no": m["bl_no"],
        "vessel": f"{up(m['vessel'])} {m['voyage']}", "arrival": fd(D["ETA"]),
        "pod": f"{up(ln['pod'])} ({ln['pod_code']})", "container": m["cont_c"], "inv": m["inv_no"],
        "mofa": m["att"], "co": m["co_no"], "phyto": m["pc_no"], "halal": m["hc_no"], "permit": "NOT STATED (DEMO)",
        "it1": "001", "ds1": up(g["short_desc"]), "hs1": g["hs"], "og1": up(ln["origin_country"]),
        "pk1": f"{m['bags']} BAGS", "nw1": kg(m["net"]), "cv1": money(t), "du1": "NOT CALCULATED",
        "t_cv": (f"USD {money(t)} (AED {money(m['aed'])} AT {AED_RATE})" if m["ae"] else f"USD {money(t)}"),
        "t_du": "NOT CALCULATED (DEMO)",
    }
    return data


# ------------------------------------------------------------------ planted problems
def plant(no, m, data, rng):
    """Apply one planted problem. Returns (answer key dict, set of doc keys expected to fail, removed doc key)."""
    D, g = m["dates"], m["goods"]
    removed = None
    if no == 1:
        bags2 = int(round(m["bags"] * 0.965))
        net2 = bags2 * g["bag_kg"]
        gross2 = round(net2 + bags2 * g["tare_kg"], 3)
        vol2 = round(m["vol"] * bags2 / m["bags"], 1)
        p = data["PKL"]
        p.update({"bn1": f"1 to {bags2}", "pk1": str(bags2), "nw1": kg(net2), "gw1": kg(gross2), "vo1": f"{vol2:.1f}",
                  "t_pk": f"{bags2} {g['bag_type']}", "t_net": kg(net2), "t_gross": kg(gross2), "t_vol": f"{vol2:.1f}",
                  "marks": p["marks"].replace(f"1 to {m['bags']}", f"1 to {bags2}")})
        key = dict(doc="PLM Packing list", field="Packages and net weight",
                   planted=f"{bags2} bags, {kg(net2)} kg net", correct=f"{m['bags']} bags, {kg(m['net'])} kg net",
                   flag=f"Packing list quantity is {100 * (1 - net2 / m['net']):.1f}% below the invoice")
        fails = {"PKL"}
    elif no == 2:
        p2 = round(m["price"] * 0.96, 2)
        t2 = round(m["net"] * p2, 2)
        data["PUR"].update({"up1": f"{p2:.2f}", "am1": money(t2), "t_amount": f"USD {money(t2)}", "t_words": words_usd(t2)})
        key = dict(doc="PO Purchase order", field="Unit price and order total",
                   planted=f"USD {p2:.2f}/kg, USD {money(t2)}", correct=f"USD {m['price']:.2f}/kg, USD {money(m['total'])}",
                   flag="Invoice unit price and total differ from the purchase order")
        fails = {"PUR"}
    elif no == 3:
        acct2 = "SPEC-ACCT-" + "".join(str(rng.randint(0, 9)) for _ in range(7))
        data["INV"]["bank"] = f"Sample Trust Bank (fictional), {m['seller']['city']}\nAccount {acct2} (USD)"
        key = dict(doc="CI Commercial invoice", field="Bank details", planted=acct2, correct=m["seller_acct"],
                   flag="Invoice beneficiary account differs from the account on file in the purchase order")
        fails = {"INV"}
    elif no == 4:
        removed = rng.choice(["PHY", "HAL", "COO", "INS"])
        names = {"PHY": "PC Phytosanitary certificate", "HAL": "HC Halal certificate",
                 "COO": "CO Certificate of origin", "INS": "IC Insurance certificate"}
        key = dict(doc=names[removed], field="Whole document", planted="Left out of the pack",
                   correct="Present", flag="A document required by the purchase order is missing")
        fails = set()
    elif no == 5:
        wrong = WRONG_HS.get(g["hs"], "2401.10")
        data["COO"]["hs1"] = wrong
        key = dict(doc="CO Certificate of origin", field="HS code", planted=wrong, correct=g["hs"],
                   flag="HS code on the certificate of origin does not fit the goods and differs from the invoice")
        fails = {"COO"}
    elif no == 6:
        other = rng.choice(OTHER_NOTIFY)
        data["BOL"]["notify"] = f"{other.upper()}\nPO BOX 00000, {m['lane']['dest_city'].upper()}\nSPEC-{m['lane']['dest_cc'].upper()}-000999"
        key = dict(doc="SBL Bill of lading", field="Notify party", planted=other, correct=m["buyer"]["name"],
                   flag="Notify party on the bill of lading is not the buyer on the invoice")
        fails = {"BOL"}
    elif no == 7:
        late = D["BL"] - dt.timedelta(days=3)
        D["LATEST"] = late
        data["PUR"].update({"latest": fd(late), "dl1": f"By {fd(late)}"})
        key = dict(doc="PO Purchase order", field="Latest shipment date", planted=fd(late),
                   correct=f"{fd(D['BL'] + dt.timedelta(days=7))} (shipped on board {fd(D['BL'])})",
                   flag="Shipped on board date is after the latest shipment date in the purchase order")
        fails = set()
    elif no == 8:
        early = D["CI"] - dt.timedelta(days=2)
        D["CERT_CO"] = early
        data["COO"].update({"cert_date": fd(early), "exp_pd": f"{m['seller']['city']}, {fd(early)}"})
        key = dict(doc="CO Certificate of origin", field="Certificate date", planted=fd(early),
                   correct=fd(D["CERT"]),
                   flag=f"Certificate of origin is dated before the invoice it cites ({m['inv_no']}, {fd(D['CI'])})")
        fails = set()
    elif no == 9:
        bad = round(m["net"] * 0.99, 3)
        data["PKL"].update({"gw1": kg(bad), "t_gross": kg(bad)})
        key = dict(doc="PLM Packing list", field="Gross weight", planted=f"{kg(bad)} kg gross against {kg(m['net'])} kg net",
                   correct=f"{kg(m['gross'])} kg gross", flag="Net weight is above gross weight on the packing list")
        fails = {"PKL"}
    elif no == 10:
        wrong_d = (m["cdigit"] + 1) % 10
        bad = f"{m['owner']} {m['serial']} {wrong_d}"
        b = data["BOL"]
        b["marks"] = b["marks"].replace(m["cont"], bad)
        key = dict(doc="SBL Bill of lading", field="Container number", planted=bad, correct=m["cont"],
                   flag="Container number on the bill of lading fails the ISO 6346 check digit")
        fails = {"BOL"}
    key = dict(problem=f"{no} {PROBLEMS[no]}", **key)
    return key, fails, removed


# ------------------------------------------------------------------ checks
def norm(x):
    return str(x).upper().replace(" ", "")


def token_failures(m, data, present):
    s = lambda k: norm(" ".join(str(v) for v in data[k].values()))
    T = {
        "inv": (m["inv_no"], ["INV", "PKL", "BOL", "COO", "EXD", "HAL", "INS", "ACC", "GRN", "IMP"]),
        "po": (m["po_no"], ["INV", "PKL", "PUR", "ACC", "GRN"]),
        "bl": (m["bl_no"], ["BOL", "ACC", "GRN", "IMP"]),
        "cont": (m["cont_c"], ["INV", "PKL", "BOL", "EXD", "HAL", "INS", "GRN", "IMP"]),
        "net": (kg(m["net"]), ["INV", "PKL", "BOL", "COO", "EXD", "HAL", "PHY", "PUR", "GRN", "IMP"]),
        "gross": (kg(m["gross"]), ["INV", "PKL", "BOL", "COO", "EXD"]),
        "hs": (m["goods"]["hs"], ["INV", "PKL", "BOL", "COO", "EXD", "HAL", "PUR", "IMP"]),
        "lot": (m["lot"], ["INV", "PKL", "HAL", "GRN"]),
        "mark": (m["mark"], ["INV", "PKL", "BOL", "COO", "INS", "PHY", "PUR"]),
        "total": (money(m["total"]), ["INV", "PUR", "EXD", "ACC", "IMP"]),
        "acct": (m["seller_acct"], ["INV", "PUR"]),
        "buyer": (m["buyer"]["name"], ["INV", "PKL", "BOL", "COO", "EXD", "HAL", "PHY", "PUR", "IMP"]),
        "seller": (m["seller"]["name"], ["INV", "PKL", "BOL", "COO", "EXD", "HAL", "INS", "PHY", "PUR", "ACC", "GRN", "IMP"]),
    }
    bad = {}
    for name, (tok, docs) in T.items():
        for d in docs:
            if d in present and norm(tok) not in s(d):
                bad.setdefault(d, []).append(name)
    return bad


def rule_failures(m):
    D, out = m["dates"], []
    if iso6346_digit(m["owner"] + m["serial"]) != m["cdigit"]:
        out.append("container check digit")
    if not (m["net"] < m["gross"] <= PAYLOAD_KG):
        out.append("weight or payload")
    if m["vol"] > SPACE_M3:
        out.append("volume above container space")
    if abs(round(m["net"] * m["price"], 2) - m["total"]) > 0.001:
        out.append("line total")
    if abs(m["fob"] + m["freight"] + m["premium"] - m["total"]) > 0.005 or m["fob"] <= 0:
        out.append("FOB breakdown")
    if abs(round(m["total"] * 1.1, 2) - m["insured"]) > 0.001:
        out.append("insured value")
    co = D.get("CERT_CO", D["CERT"])
    chain = [D["PO"], D["ACCEPT"], D["CI"], D["PC_INSP"], D["CERT"], D["ED_REG"], D["BL"], D["ED_CONF"]]
    if any(x >= y for x, y in zip(chain, chain[1:])) or co < D["CI"]:
        out.append("date order")
    if not (D["BL"] < D["PRESENTED"] < D["DAN"] and D["BL"] < D["ETA"] < D["IMD"] < D["REL"] < D["GRN"]):
        out.append("date order after shipment")
    if D["LATEST"] < D["BL"]:
        out.append("late shipment")
    return out


def pdf_text_checks(path, allowed):
    try:
        from pypdf import PdfReader
    except Exception:
        return []
    r = PdfReader(path)
    txt = " ".join((p.extract_text() or "") for p in r.pages)
    probs = []
    if len(r.pages) != 1:
        probs.append("more than one page")
    if "SPECIMEN" not in txt.upper():
        probs.append("no specimen mark")
    low = txt.lower()
    for a in allowed:
        low = low.replace(a.lower(), "")
    if "orbitra" in low:
        probs.append("mentions Orbitra")
    return probs


# ------------------------------------------------------------------ output
def render_pdf(spec, data, path, title):
    c = rl_canvas.Canvas(path, pagesize=A4)
    c.setTitle(title)
    c.setAuthor("Specimen (synthetic test data)")
    c.setCreator("Specimen generator")
    c.setSubject("SPECIMEN \u00b7 SYNTHETIC TEST DATA \u00b7 NOT A REAL TRADE")
    d = fit(c, spec, data)
    c.showPage()
    c.save()
    return d.y0 <= LIMIT


def answer_sheet(m):
    ln, D, g = m["lane"], m["dates"], m["goods"]
    you = "Buying" if m["tester_is_buyer"] else "Selling"
    ref = m["po_no"] if m["tester_is_buyer"] else m["inv_no"]
    rows = [("You are", you), ("Counterparty", m["counterparty"]),
            ("Origin", f"{ln['pol']}, {ln['origin_country']}"), ("Destination", f"{ln['pod']}, {ln['dest_country']}"),
            ("ETD", fh(D["BL"])), ("Incoterm", "CIF"), ("Quantity", tonnes(m["net"])),
            ("Internal reference", ref), ("Goods description", g["inv_desc"]), ("ETA", fh(D["ETA"]))]
    mate = None
    if m["teammate"]:
        mate = ["Selling" if m["tester_is_buyer"] else "Buying", m["tester"], rows[2][1], rows[3][1], rows[4][1],
                "CIF", rows[6][1], m["inv_no"] if m["tester_is_buyer"] else m["po_no"], rows[8][1], rows[9][1]]
    return rows, mate


def upload_note(m):
    if m["tester_is_buyer"]:
        return ("Upload the Buyer uploads folder. The Seller uploads folder holds what your seller sends you: "
                + ("send it to your teammate, who uploads it." if m["teammate"] else
                   "upload it too to see the whole trade."))
    return ("Upload the Seller uploads folder. The purchase order in Buyer uploads is what your buyer sent you. "
            + ("Send the Buyer uploads folder to your teammate, who uploads it." if m["teammate"] else
               "Upload the Buyer uploads folder too to see the whole trade."))


def main(argv=None):
    ap = argparse.ArgumentParser(description="Orbitra demo trade pack generator " + VERSION)
    ap.add_argument("--company", required=True)
    ap.add_argument("--role", required=True, choices=["buying", "selling", "buyer", "seller", "buy", "sell"])
    ap.add_argument("--teammate", default="")
    ap.add_argument("--goods", default="")
    ap.add_argument("--goods-json", default="")
    ap.add_argument("--lane-json", default="")
    ap.add_argument("--problem", default="clean")
    ap.add_argument("--today", default="")
    ap.add_argument("--etd-days", type=int, default=4)
    ap.add_argument("--seed", type=int, default=None)
    ap.add_argument("--out", default="demo_trade_pack_output")
    a = ap.parse_args(argv)
    a.goods = a.goods.strip().lower()
    if a.goods in ("soy", "soya", "soybean"):
        a.goods = "soybeans"
    if a.goods in ("maize", "yellow corn"):
        a.goods = "corn"
    if a.goods in ("black pepper",):
        a.goods = "pepper"
    if a.goods in ("green coffee", "arabica"):
        a.goods = "coffee"
    seed = a.seed if a.seed is not None else random.SystemRandom().randint(1, 10 ** 6)
    rng = random.Random(seed)

    prob = a.problem.strip().lower()
    surprise = prob == "surprise"
    if surprise:
        pno = rng.randint(1, 10)
    elif prob in ("", "clean", "none", "0"):
        pno = 0
    else:
        try:
            pno = int(prob.split()[0])
        except ValueError:
            pno = next((k for k, v in PROBLEMS.items() if v.lower() == prob), -1)
        if pno not in PROBLEMS:
            sys.exit(f"Unknown problem '{a.problem}'. Use clean, surprise or 1 to 10.")

    m = build_master(a, rng)
    cx = dict(issuers=issuers(m), br_origin=m["br"],
              imp_label=("Importer code" if m["ae"] else "Importer ID"))
    seller_specs, buyer_specs = build_specs(cx)
    data = build_data(m)

    pre = rule_failures(m)
    if pre:
        sys.exit("Self check failed before planting: " + ", ".join(pre))

    key, expected, removed = (None, set(), None)
    if pno:
        key, expected, removed = plant(pno, m, data, rng)

    present = {sp["key"] for sp in seller_specs + buyer_specs} - ({removed} if removed else set())
    tok = token_failures(m, data, present)
    rules = rule_failures(m)
    problems = []
    if set(tok) != expected:
        problems.append(f"consistency check mismatch: {tok}, expected breaks in {sorted(expected) or 'none'}")
    allowed_rules = {7: ["late shipment"], 8: ["date order"]}.get(pno, [])
    if sorted(rules) != sorted(allowed_rules):
        problems.append(f"rule check mismatch: {rules}")

    out = os.path.abspath(a.out)
    pack = os.path.join(out, "Demo trade pack")
    sdir, bdir = os.path.join(pack, "Seller uploads"), os.path.join(pack, "Buyer uploads")
    os.makedirs(sdir, exist_ok=True)
    os.makedirs(bdir, exist_ok=True)
    for d0 in (sdir, bdir):
        for f in os.listdir(d0):
            if f.endswith(".pdf"):
                os.remove(os.path.join(d0, f))
    allowed = [m["tester"], m["counterparty"]]
    written = []
    for spec in seller_specs + buyer_specs:
        if spec["key"] == removed:
            continue
        folder = sdir if spec["upload"] == "Seller" else bdir
        path = os.path.join(folder, spec["file"] + ".pdf")
        ok = render_pdf(spec, data[spec["key"]], path, f"{spec['title']} (specimen)")
        if not ok:
            problems.append(f"{spec['file']}: content runs past the page")
        for p in pdf_text_checks(path, allowed):
            problems.append(f"{spec['file']}: {p}")
        written.append(path)

    rows, mate = answer_sheet(m)
    D, g = m["dates"], m["goods"]
    lines = ["ADD A TRADE VALUES (type these into orbitra.trade, in this order)", ""]
    w0 = max(len(r[0]) for r in rows) + 2
    w1 = max(len(r[1]) for r in rows) + 3
    if mate:
        lines.append("Field".ljust(w0) + "You type".ljust(w1) + "Your teammate types")
    for i, (k, v) in enumerate(rows):
        lines.append(f"{k.ljust(w0)}{v.ljust(w1) if mate else v}" + (mate[i] if mate else ""))
    lines += ["", "WHAT TO UPLOAD", upload_note(m), "",
              "ASSUMPTIONS",
              f"Prices are illustrative, not market data: USD {m['price']:.2f}/kg CIF, freight USD {money(m['freight'])}, "
              f"insurance premium {PREMIUM_RATE * 100:.2f}% of 110% of the invoice value.",
              f"Active trade: shipment on {fh(D['BL'])}, {(D['BL'] - D['TODAY']).days} days from today. Transit "
              f"{m['lane']['transit_days']} days. Documents dated after today (export confirmation, bill of lading, "
              f"acceptance notice, import record, receipt note) carry their expected dates.",
              "Every party, issuer and number is fictional. Every page is marked SPECIMEN.",
              "", f"Generator {VERSION} \u00b7 seed {seed}"]
    sheet = "\n".join(lines) + "\n"
    with open(os.path.join(pack, "Add a trade values.txt"), "w", encoding="utf-8") as fh_:
        fh_.write(sheet)

    zpath = os.path.join(out, "Demo trade pack.zip")
    with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
        for root, _, files in os.walk(pack):
            for f in sorted(files):
                full = os.path.join(root, f)
                z.write(full, os.path.relpath(full, out))
    kpath = os.path.join(out, "Answer key.txt")
    if os.path.exists(kpath):
        os.remove(kpath)
    if key:
        with open(kpath, "w", encoding="utf-8") as fk:
            fk.write("ANSWER KEY (open only after SCOUT has run)\n\n"
                     + "\n".join(f"{k.capitalize().ljust(10)}{v}" for k, v in
                                 (("Problem", key["problem"]), ("Document", key["doc"]), ("Field", key["field"]),
                                  ("Planted", key["planted"]), ("Correct", key["correct"]),
                                  ("Flag", key["flag"])))
                     + f"\n\nEverything else in the pack is consistent. Seed {seed}.\n")

    summary = dict(ok=not problems, problems=problems, zip=zpath, answer_key=kpath if key else None,
                   documents=len(written), planted=("surprise" if surprise else (PROBLEMS[pno] if pno else "none")),
                   answer_sheet=[{"field": k, "value": v, **({"teammate": mate[i]} if mate else {})}
                                 for i, (k, v) in enumerate(rows)],
                   upload=upload_note(m), seed=seed)
    print(json.dumps(summary, indent=2, ensure_ascii=False))
    return 0 if not problems else 1


if __name__ == "__main__":
    sys.exit(main())
