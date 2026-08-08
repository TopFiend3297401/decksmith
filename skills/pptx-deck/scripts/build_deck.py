#!/usr/bin/env python3
"""decksmith — build a PowerPoint (.pptx) from a JSON deck spec.

Zero dependencies: emits Office Open XML directly (a .pptx is a zip of XML
parts), so it runs anywhere Python 3.8+ exists. Output opens in PowerPoint,
LibreOffice Impress, Keynote and Google Slides.

Usage:
    python3 build_deck.py spec.json out.pptx

See SKILL.md (or examples/) for the spec schema.
"""

import json
import sys
import zipfile
from datetime import datetime, timezone

# ── Geometry (EMU: 914400 per inch). 16:9 deck. ────────────────────────────
SLIDE_W = 12192000
SLIDE_H = 6858000
MARGIN = 685800  # 0.75"


def EMU(inches: float) -> int:
    return int(inches * 914400)


def esc(s) -> str:
    return (
        str(s)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


# ── Theme ──────────────────────────────────────────────────────────────────
DEFAULT_THEME = {
    "brand": "1E3A8A",    # deep blue
    "accent": "F59E0B",   # amber
    "bg": "FFFFFF",
    "surface": "F1F5F9",
    "text": "0F172A",
    "muted": "64748B",
    "onBrand": "FFFFFF",
    "onBrandMuted": "BFDBFE",
    "font": "Calibri",
}


class Deck:
    def __init__(self, spec):
        self.meta = spec.get("meta", {})
        self.theme = {**DEFAULT_THEME, **spec.get("theme", {})}
        self.footer = spec.get("footer", "")
        self.slides_spec = spec.get("slides", [])
        self._id = 1
        self.slides_xml = []

    # ── low-level shape builders ───────────────────────────────────────────
    def _next_id(self):
        self._id += 1
        return self._id

    def rect(self, x, y, w, h, fill, rounded=False, line=None, line_w=12700):
        geom = "roundRect" if rounded else "rect"
        adj = '<a:avLst><a:gd name="adj" fmla="val 8000"/></a:avLst>' if rounded else "<a:avLst/>"
        ln = (
            f'<a:ln w="{line_w}"><a:solidFill><a:srgbClr val="{line}"/></a:solidFill></a:ln>'
            if line
            else "<a:ln><a:noFill/></a:ln>"
        )
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{self._next_id()}" name="rect"/>'
            f"<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>"
            f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
            f'<a:prstGeom prst="{geom}">{adj}</a:prstGeom>'
            f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>{ln}</p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
        )

    def run(self, text, size, color, bold=False, italic=False, font=None):
        f = font or self.theme["font"]
        b = ' b="1"' if bold else ""
        i = ' i="1"' if italic else ""
        return (
            f'<a:r><a:rPr lang="en-GB" sz="{size}"{b}{i} dirty="0">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{esc(f)}"/></a:rPr><a:t>{esc(text)}</a:t></a:r>'
        )

    def para(self, runs, align="l", bullet=None, indent_level=0, space_after=600,
             line_spc=100000, bullet_color=None):
        """runs: list of run() XML strings. bullet: None | '•' | '–' etc."""
        marL = 285750 * (indent_level + (1 if bullet else 0))
        indent = -285750 if bullet else 0
        pos = f' marL="{marL}" indent="{indent}"' if (bullet or indent_level) else ""
        if bullet:
            bc = bullet_color or self.theme["accent"]
            bu = (
                f'<a:buClr><a:srgbClr val="{bc}"/></a:buClr>'
                f'<a:buFont typeface="Arial"/><a:buChar char="{esc(bullet)}"/>'
            )
        else:
            bu = "<a:buNone/>"
        return (
            f'<a:p><a:pPr{pos} algn="{align}">'
            f'<a:lnSpc><a:spcPct val="{line_spc}"/></a:lnSpc>'
            f'<a:spcAft><a:spcPts val="{space_after}"/></a:spcAft>{bu}</a:pPr>'
            + "".join(runs)
            + "</a:p>"
        )

    def textbox(self, x, y, w, h, paras, anchor="t"):
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{self._next_id()}" name="text"/>'
            f'<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>'
            f'<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square" anchor="{anchor}" lIns="0" rIns="0">'
            f"<a:normAutofit/></a:bodyPr><a:lstStyle/>"
            + "".join(paras)
            + "</p:txBody></p:sp>"
        )

    # ── slide furniture ────────────────────────────────────────────────────
    def _chrome(self, idx, on_brand=False):
        """Footer + page number on content slides."""
        shapes = []
        color = self.theme["onBrandMuted"] if on_brand else self.theme["muted"]
        if self.footer:
            shapes.append(
                self.textbox(
                    MARGIN, SLIDE_H - EMU(0.42), EMU(8), EMU(0.3),
                    [self.para([self.run(self.footer, 1000, color)], space_after=0)],
                )
            )
        shapes.append(
            self.textbox(
                SLIDE_W - MARGIN - EMU(0.8), SLIDE_H - EMU(0.42), EMU(0.8), EMU(0.3),
                [self.para([self.run(str(idx), 1000, color)], align="r", space_after=0)],
            )
        )
        return "".join(shapes)

    def _title_block(self, title, kicker=None):
        shapes = [
            # accent tick
            self.rect(MARGIN, EMU(0.62), EMU(0.55), EMU(0.075), self.theme["accent"]),
        ]
        paras = []
        if kicker:
            paras.append(
                self.para(
                    [self.run(kicker.upper(), 1100, self.theme["muted"], bold=True)],
                    space_after=200,
                )
            )
        paras.append(
            self.para([self.run(title, 2600, self.theme["text"], bold=True)], space_after=0)
        )
        shapes.append(
            self.textbox(MARGIN, EMU(0.78), SLIDE_W - 2 * MARGIN, EMU(1.15), paras)
        )
        return "".join(shapes), EMU(2.1)  # content starts below

    # ── slide types ────────────────────────────────────────────────────────
    def s_title(self, s, idx):
        t = self.theme
        shapes = [self.rect(0, 0, SLIDE_W, SLIDE_H, t["brand"])]
        shapes.append(self.rect(MARGIN, EMU(2.02), EMU(1.1), EMU(0.09), t["accent"]))
        paras = [
            self.para([self.run(s.get("title", ""), 4400, t["onBrand"], bold=True)],
                      space_after=800),
        ]
        if s.get("subtitle"):
            paras.append(
                self.para([self.run(s["subtitle"], 1800, t["onBrandMuted"])], space_after=0)
            )
        shapes.append(
            self.textbox(MARGIN, EMU(2.35), SLIDE_W - 2 * MARGIN, EMU(2.6), paras)
        )
        meta_bits = [b for b in (s.get("presenter"), s.get("date"), s.get("contact")) if b]
        if meta_bits:
            shapes.append(
                self.textbox(
                    MARGIN, SLIDE_H - EMU(0.95), SLIDE_W - 2 * MARGIN, EMU(0.5),
                    [self.para(
                        [self.run("   ·   ".join(meta_bits), 1200, t["onBrandMuted"])],
                        space_after=0)],
                )
            )
        return "".join(shapes)

    def s_section(self, s, idx):
        t = self.theme
        shapes = [self.rect(0, 0, SLIDE_W, SLIDE_H, t["brand"])]
        if s.get("number"):
            shapes.append(
                self.textbox(
                    MARGIN, EMU(1.7), SLIDE_W - 2 * MARGIN, EMU(1.3),
                    [self.para([self.run(str(s["number"]), 6600, t["accent"], bold=True)],
                               space_after=0)],
                )
            )
        shapes.append(
            self.textbox(
                MARGIN, EMU(3.1), SLIDE_W - 2 * MARGIN, EMU(1.6),
                [self.para([self.run(s.get("title", ""), 3600, t["onBrand"], bold=True)],
                           space_after=300)]
                + ([self.para([self.run(s["subtitle"], 1500, t["onBrandMuted"])],
                              space_after=0)] if s.get("subtitle") else []),
            )
        )
        shapes.append(self._chrome(idx, on_brand=True))
        return "".join(shapes)

    def _bullet_paras(self, bullets):
        t = self.theme
        paras = []
        for b in bullets:
            if isinstance(b, str):
                paras.append(
                    self.para([self.run(b, 1600, t["text"])], bullet="•", space_after=800)
                )
            else:
                head_runs = []
                if b.get("t"):
                    lead = b.get("lead")
                    if lead:
                        head_runs.append(self.run(lead + " — ", 1600, t["text"], bold=True))
                        head_runs.append(self.run(b["t"], 1600, t["text"]))
                    else:
                        head_runs.append(self.run(b["t"], 1600, t["text"]))
                paras.append(self.para(head_runs, bullet="•", space_after=300 if b.get("sub") else 800))
                for subline in b.get("sub", []):
                    paras.append(
                        self.para([self.run(subline, 1300, t["muted"])],
                                  bullet="–", indent_level=1, space_after=500,
                                  bullet_color=t["muted"])
                    )
        return paras

    def s_bullets(self, s, idx):
        head, top = self._title_block(s.get("title", ""), s.get("kicker"))
        shapes = [head]
        bullets = s.get("bullets", [])
        cols = int(s.get("columns", 1))
        area_w = SLIDE_W - 2 * MARGIN
        area_h = SLIDE_H - top - EMU(0.7)
        if cols == 2 and len(bullets) > 1:
            half = (len(bullets) + 1) // 2
            col_w = (area_w - EMU(0.5)) // 2
            shapes.append(self.textbox(MARGIN, top, col_w, area_h,
                                       self._bullet_paras(bullets[:half])))
            shapes.append(self.textbox(MARGIN + col_w + EMU(0.5), top, col_w, area_h,
                                       self._bullet_paras(bullets[half:])))
        else:
            shapes.append(self.textbox(MARGIN, top, area_w, area_h,
                                       self._bullet_paras(bullets)))
        if s.get("aside"):
            # bottom callout strip
            shapes.append(self.rect(MARGIN, SLIDE_H - EMU(1.25), area_w, EMU(0.62),
                                    self.theme["surface"], rounded=True))
            shapes.append(
                self.textbox(MARGIN + EMU(0.25), SLIDE_H - EMU(1.17), area_w - EMU(0.5),
                             EMU(0.5),
                             [self.para([self.run(s["aside"], 1300, self.theme["text"],
                                                  italic=True)], space_after=0)],
                             anchor="ctr")
            )
        shapes.append(self._chrome(idx))
        return "".join(shapes)

    def s_stats(self, s, idx):
        t = self.theme
        head, top = self._title_block(s.get("title", ""), s.get("kicker"))
        shapes = [head]
        items = s.get("items", [])[:4]
        n = max(len(items), 1)
        gap = EMU(0.3)
        area_w = SLIDE_W - 2 * MARGIN
        tile_w = (area_w - gap * (n - 1)) // n
        tile_h = EMU(2.6)
        for i, it in enumerate(items):
            x = MARGIN + i * (tile_w + gap)
            shapes.append(self.rect(x, top, tile_w, tile_h, t["surface"], rounded=True))
            shapes.append(self.rect(x, top, EMU(0.06), tile_h, t["accent"]))
            shapes.append(
                self.textbox(
                    x + EMU(0.25), top + EMU(0.3), tile_w - EMU(0.5), tile_h - EMU(0.6),
                    [self.para([self.run(it.get("value", ""), 3200, t["brand"], bold=True)],
                               space_after=300),
                     self.para([self.run(it.get("label", ""), 1250, t["text"])],
                               space_after=0)],
                )
            )
        if s.get("note"):
            shapes.append(
                self.textbox(MARGIN, top + tile_h + EMU(0.25), area_w, EMU(0.8),
                             [self.para([self.run(s["note"], 1300, t["muted"])],
                                        space_after=0)])
            )
        shapes.append(self._chrome(idx))
        return "".join(shapes)

    def s_columns(self, s, idx):
        t = self.theme
        head, top = self._title_block(s.get("title", ""), s.get("kicker"))
        shapes = [head]
        items = s.get("items", [])[:3]
        n = max(len(items), 1)
        gap = EMU(0.3)
        area_w = SLIDE_W - 2 * MARGIN
        card_w = (area_w - gap * (n - 1)) // n
        card_h = SLIDE_H - top - EMU(0.85)
        for i, it in enumerate(items):
            x = MARGIN + i * (card_w + gap)
            shapes.append(self.rect(x, top, card_w, card_h, t["surface"], rounded=True))
            paras = [self.para([self.run(it.get("h", ""), 1500, t["brand"], bold=True)],
                               space_after=500)]
            body = it.get("body", "")
            lines = body if isinstance(body, list) else [body]
            for ln in lines:
                paras.append(self.para([self.run(ln, 1250, t["text"])], space_after=500))
            shapes.append(
                self.textbox(x + EMU(0.25), top + EMU(0.28), card_w - EMU(0.5),
                             card_h - EMU(0.55), paras)
            )
        shapes.append(self._chrome(idx))
        return "".join(shapes)

    def s_quote(self, s, idx):
        t = self.theme
        shapes = [self.rect(0, 0, SLIDE_W, SLIDE_H, t["surface"])]
        shapes.append(
            self.textbox(MARGIN, EMU(1.1), EMU(1.2), EMU(1.4),
                         [self.para([self.run("“", 9000, t["accent"], bold=True)],
                                    space_after=0)])
        )
        shapes.append(
            self.textbox(
                MARGIN + EMU(0.2), EMU(2.3), SLIDE_W - 2 * MARGIN - EMU(0.4), EMU(2.6),
                [self.para([self.run(s.get("text", ""), 2200, t["text"], italic=True)],
                           space_after=600)]
                + ([self.para([self.run("— " + s["attribution"], 1400, t["muted"])],
                              space_after=0)] if s.get("attribution") else []),
            )
        )
        shapes.append(self._chrome(idx))
        return "".join(shapes)

    def s_closing(self, s, idx):
        t = self.theme
        shapes = [self.rect(0, 0, SLIDE_W, SLIDE_H, t["brand"])]
        shapes.append(self.rect(MARGIN, EMU(1.9), EMU(1.1), EMU(0.09), t["accent"]))
        paras = [self.para([self.run(s.get("title", ""), 3600, t["onBrand"], bold=True)],
                           space_after=700)]
        for line in s.get("lines", []):
            paras.append(self.para([self.run(line, 1600, t["onBrandMuted"])],
                                   space_after=400))
        shapes.append(
            self.textbox(MARGIN, EMU(2.25), SLIDE_W - 2 * MARGIN, EMU(3.4), paras)
        )
        return "".join(shapes)

    # ── assembly ───────────────────────────────────────────────────────────
    def build_slides(self):
        builders = {
            "title": self.s_title,
            "section": self.s_section,
            "bullets": self.s_bullets,
            "stats": self.s_stats,
            "columns": self.s_columns,
            "quote": self.s_quote,
            "closing": self.s_closing,
        }
        for i, s in enumerate(self.slides_spec, start=1):
            kind = s.get("type", "bullets")
            if kind not in builders:
                raise SystemExit(f"Unknown slide type: {kind!r} (slide {i})")
            body = builders[kind](s, i)
            bg = ""
            if kind in ("bullets", "stats", "columns"):
                bg = (f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{self.theme["bg"]}"/>'
                      f"</a:solidFill><a:effectLst/></p:bgPr></p:bg>")
            xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                f"<p:cSld>{bg}<p:spTree>"
                '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
                '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                + body
                + "</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"
            )
            self.slides_xml.append(xml)


# ── static parts ───────────────────────────────────────────────────────────
def content_types(n_slides):
    overrides = "".join(
        f'<Override PartName="/ppt/slides/slide{i}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for i in range(1, n_slides + 1)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
        + overrides +
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        "</Types>"
    )


ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
    "</Relationships>"
)


def presentation_xml(n_slides):
    slide_ids = "".join(
        f'<p:sldId id="{256 + i}" r:id="rId{i + 2}"/>' for i in range(n_slides)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f"<p:sldIdLst>{slide_ids}</p:sldIdLst>"
        f'<p:sldSz cx="{SLIDE_W}" cy="{SLIDE_H}"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        "</p:presentation>"
    )


def presentation_rels(n_slides):
    rels = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
    ]
    for i in range(n_slides):
        rels.append(
            f'<Relationship Id="rId{i + 2}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
            f'Target="slides/slide{i + 1}.xml"/>'
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(rels)
        + "</Relationships>"
    )


EMPTY_SPTREE = (
    "<p:spTree>"
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    "</p:spTree>"
)

SLIDE_MASTER = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    f"<p:cSld>{EMPTY_SPTREE}</p:cSld>"
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
    'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" '
    'hlink="hlink" folHlink="folHlink"/>'
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
    "</p:sldMaster>"
)

SLIDE_MASTER_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
    "</Relationships>"
)

SLIDE_LAYOUT = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">'
    f"<p:cSld>{EMPTY_SPTREE}</p:cSld>"
    "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"
    "</p:sldLayout>"
)

SLIDE_LAYOUT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
    "</Relationships>"
)

SLIDE_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
    "</Relationships>"
)


def theme_xml(font):
    def scheme_fills():
        return (
            '<a:fillStyleLst>'
            '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            '</a:fillStyleLst>'
            '<a:lnStyleLst>'
            '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
            '<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
            '<a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
            '</a:lnStyleLst>'
            '<a:effectStyleLst>'
            '<a:effectStyle><a:effectLst/></a:effectStyle>'
            '<a:effectStyle><a:effectLst/></a:effectStyle>'
            '<a:effectStyle><a:effectLst/></a:effectStyle>'
            '</a:effectStyleLst>'
            '<a:bgFillStyleLst>'
            '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
            '</a:bgFillStyleLst>'
        )

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="decksmith">'
        "<a:themeElements>"
        '<a:clrScheme name="decksmith">'
        '<a:dk1><a:srgbClr val="0F172A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
        '<a:dk2><a:srgbClr val="1E3A8A"/></a:dk2><a:lt2><a:srgbClr val="F1F5F9"/></a:lt2>'
        '<a:accent1><a:srgbClr val="1E3A8A"/></a:accent1><a:accent2><a:srgbClr val="F59E0B"/></a:accent2>'
        '<a:accent3><a:srgbClr val="0EA5E9"/></a:accent3><a:accent4><a:srgbClr val="10B981"/></a:accent4>'
        '<a:accent5><a:srgbClr val="8B5CF6"/></a:accent5><a:accent6><a:srgbClr val="EF4444"/></a:accent6>'
        '<a:hlink><a:srgbClr val="1D4ED8"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>'
        "</a:clrScheme>"
        f'<a:fontScheme name="decksmith">'
        f'<a:majorFont><a:latin typeface="{esc(font)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
        f'<a:minorFont><a:latin typeface="{esc(font)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>'
        "</a:fontScheme>"
        f'<a:fmtScheme name="decksmith">{scheme_fills()}</a:fmtScheme>'
        "</a:themeElements>"
        "</a:theme>"
    )


def core_props(meta):
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{esc(meta.get('title', ''))}</dc:title>"
        f"<dc:creator>{esc(meta.get('author', 'decksmith'))}</dc:creator>"
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>'
        "</cp:coreProperties>"
    )


def app_props(n_slides):
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        "<Application>decksmith</Application>"
        f"<Slides>{n_slides}</Slides>"
        "</Properties>"
    )


def main():
    if len(sys.argv) != 3:
        raise SystemExit("usage: build_deck.py <spec.json> <out.pptx>")
    spec_path, out_path = sys.argv[1], sys.argv[2]

    # A bare filename lands in DECKSMITH_OUTPUT_DIR when set — point that at a
    # synced folder (Nextcloud, Syncthing, …) and every deck arrives on every
    # machine. An explicit path in the argument always wins.
    import os
    out_dir = os.environ.get("DECKSMITH_OUTPUT_DIR")
    if out_dir and os.sep not in out_path:
        os.makedirs(out_dir, exist_ok=True)
        out_path = os.path.join(out_dir, out_path)
    with open(spec_path) as f:
        spec = json.load(f)

    deck = Deck(spec)
    deck.build_slides()
    n = len(deck.slides_xml)
    if n == 0:
        raise SystemExit("spec has no slides")

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types(n))
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("docProps/core.xml", core_props(deck.meta))
        z.writestr("docProps/app.xml", app_props(n))
        z.writestr("ppt/presentation.xml", presentation_xml(n))
        z.writestr("ppt/_rels/presentation.xml.rels", presentation_rels(n))
        z.writestr("ppt/slideMasters/slideMaster1.xml", SLIDE_MASTER)
        z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", SLIDE_MASTER_RELS)
        z.writestr("ppt/slideLayouts/slideLayout1.xml", SLIDE_LAYOUT)
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", SLIDE_LAYOUT_RELS)
        z.writestr("ppt/theme/theme1.xml", theme_xml(deck.theme["font"]))
        for i, xml in enumerate(deck.slides_xml, start=1):
            z.writestr(f"ppt/slides/slide{i}.xml", xml)
            z.writestr(f"ppt/slides/_rels/slide{i}.xml.rels", SLIDE_RELS)

    print(f"wrote {out_path}: {n} slides")


if __name__ == "__main__":
    main()
