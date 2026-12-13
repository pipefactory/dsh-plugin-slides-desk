#!/usr/bin/env python3
"""Convert PowerPoint .pptx decks into a directory of per-slide HTML documents.

Design:
- Real selectable text (HTML), vector shapes (inline SVG).
- Off-canvas shapes stay visible by default: the slide canvas does not clip its
  children; a CSS-only page switch can clip it for inspection.
- One page per file (`slides/slide-NNN/slide.html`), every page a complete
  self-contained document with identical page chrome.
- One desk per deck: `<stem>.desk/` holds the uploaded deck as `source.pptx`
  plus `slides/slide-NNN/slide.html`. The converter writes nothing else; the
  Slides Desk plugin adds `desk.json` beside them.
- No third-party Python dependencies (stdlib only).

The converter intentionally targets the common OOXML subset described in
``docs/html-contract.md``. Unsupported constructs get a visible fallback and a
warning instead of being silently dropped.
"""

from __future__ import annotations

import argparse
import base64
import colorsys
import hashlib
import html as html_mod
import json
import math
import os
import posixpath
import re
import shutil
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable, Optional

# ---------------------------------------------------------------------------
# Constants and namespaces
# ---------------------------------------------------------------------------

EMU_PER_INCH = 914400
EMU_PER_PT = 12700

# Version of the ppt-like HTML contract this converter writes. Bump it when the
# markup or attribute semantics change; consumers validate the value, never the
# producer's name.
CONTRACT_VERSION = "1"

# Version of this program. The desk layout (source.pptx beside slides/) is a
# producer-side convention, not a contract change, so CONTRACT_VERSION stays 1.
VERSION = "1.1"

# A desk is the one directory a conversion leaves behind: the uploaded deck,
# and the page tree. Its default name is `<stem>.desk`; the Slides Desk plugin
# adds `desk.json` beside them.
SOURCE_NAME = "source.pptx"
# argparse `const` for `--report` without a path: write the report to the
# system temp directory instead of the desk.
TEMP_REPORT = object()

# Warning kinds that make a slide unsafe to rebuild from HTML: the geometry on
# the page is a stand-in for content the HTML cannot express.
FROZEN_KINDS = frozenset({"unsupported-graphic-frame", "missing-image"})
DEGRADED_KINDS = frozenset(
    {"unsupported-preset", "group-rotation", "missing-transform", "vertical-text"}
)
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

# Global typography calibration. These are tuned once against the reference
# deck and apply to every slide; they are not per-shape offsets.
LINE_HEIGHT = 1.21
CENTER_TEXT_SHIFT_PX_AT_1320 = 2.0

DEFAULT_INSETS = (91440, 45720, 91440, 45720)  # l, t, r, b


def qn(prefix: str, tag: str) -> str:
    return "{%s}%s" % (NS[prefix], tag)


def lname(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def first_color(parent: Optional[ET.Element]) -> Optional[ET.Element]:
    if parent is None:
        return None
    for child in list(parent):
        if lname(child.tag) in (
            "srgbClr",
            "schemeClr",
            "sysClr",
            "prstClr",
            "hslClr",
            "scrgbClr",
        ):
            return child
    return None


def color_children(parent: Optional[ET.Element]) -> list[ET.Element]:
    if parent is None:
        return []
    return [
        child
        for child in list(parent)
        if lname(child.tag)
        in ("srgbClr", "schemeClr", "sysClr", "prstClr", "hslClr", "scrgbClr")
    ]


def int_attr(el: Optional[ET.Element], name: str, default: int = 0) -> int:
    if el is None:
        return default
    raw = el.get(name)
    if raw is None or raw == "":
        return default
    try:
        return int(raw)
    except ValueError:
        return default


def bool_attr(el: Optional[ET.Element], name: str) -> Optional[bool]:
    if el is None:
        return None
    raw = el.get(name)
    if raw is None:
        return None
    return raw not in ("0", "false", "False")


class ConversionError(RuntimeError):
    pass


# ---------------------------------------------------------------------------
# Colors
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class Color:
    r: int
    g: int
    b: int
    a: float = 1.0

    @property
    def rgb(self) -> tuple[int, int, int]:
        return (
            max(0, min(255, int(round(self.r)))),
            max(0, min(255, int(round(self.g)))),
            max(0, min(255, int(round(self.b)))),
        )

    def hex(self) -> str:
        r, g, b = self.rgb
        return "#%02X%02X%02X" % (r, g, b)

    def css(self) -> str:
        if self.a >= 0.999:
            return self.hex()
        r, g, b = self.rgb
        return "rgba(%d,%d,%d,%.4f)" % (r, g, b, max(0.0, min(1.0, self.a)))


PRESET_COLORS = {
    "black": Color(0, 0, 0),
    "white": Color(255, 255, 255),
    "red": Color(255, 0, 0),
    "green": Color(0, 128, 0),
    "blue": Color(0, 0, 255),
    "yellow": Color(255, 255, 0),
    "gray": Color(128, 128, 128),
    "grey": Color(128, 128, 128),
    "darkGray": Color(169, 169, 169),
    "lightGray": Color(211, 211, 211),
    "orange": Color(255, 165, 0),
    "purple": Color(128, 0, 128),
    "cyan": Color(0, 255, 255),
    "magenta": Color(255, 0, 255),
}


def hex_to_color(value: str, alpha: float = 1.0) -> Color:
    value = (value or "000000").strip().lstrip("#")
    if len(value) == 8:  # AARRGGBB
        return Color(
            int(value[2:4], 16),
            int(value[4:6], 16),
            int(value[6:8], 16),
            int(value[0:2], 16) / 255.0,
        )
    if len(value) < 6:
        value = value.ljust(6, "0")
    return Color(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16), alpha)


def srgb_to_linear(v: float) -> float:
    v = max(0.0, min(1.0, v))
    return v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4


def linear_to_srgb(v: float) -> float:
    v = max(0.0, min(1.0, v))
    return 12.92 * v if v <= 0.0031308 else 1.055 * (v ** (1.0 / 2.4)) - 0.055


def _linear(c: Color) -> tuple[float, float, float]:
    return (
        srgb_to_linear(c.r / 255.0),
        srgb_to_linear(c.g / 255.0),
        srgb_to_linear(c.b / 255.0),
    )


def _from_linear(rgb: tuple[float, float, float], alpha: float = 1.0) -> Color:
    return Color(
        linear_to_srgb(rgb[0]) * 255.0,
        linear_to_srgb(rgb[1]) * 255.0,
        linear_to_srgb(rgb[2]) * 255.0,
        alpha,
    )


def linear_shade(c: Color, factor: float) -> Color:
    r, g, b = _linear(c)
    return _from_linear((r * factor, g * factor, b * factor), c.a)


def linear_tint(c: Color, factor: float) -> Color:
    r, g, b = _linear(c)
    return _from_linear(
        (
            r + (1.0 - r) * factor,
            g + (1.0 - g) * factor,
            b + (1.0 - b) * factor,
        ),
        c.a,
    )


def _hsl_adjust(c: Color, lum_mult: Optional[float] = None, lum_add: Optional[float] = None,
                sat_mult: Optional[float] = None) -> Color:
    h, l, s = colorsys.rgb_to_hls(c.r / 255.0, c.g / 255.0, c.b / 255.0)
    if lum_mult is not None:
        l *= lum_mult
    if lum_add is not None:
        l += (1.0 - l) * lum_add
    if sat_mult is not None:
        s *= sat_mult
    r, g, b = colorsys.hls_to_rgb(h, max(0.0, min(1.0, l)), max(0.0, min(1.0, s)))
    return Color(r * 255.0, g * 255.0, b * 255.0, c.a)


def apply_mods(base: Color, el: ET.Element) -> Color:
    c = base
    for mod in list(el):
        tag = lname(mod.tag)
        val = int_attr(mod, "val", 100000)
        if tag == "shade":
            c = linear_shade(c, max(0.0, val / 100000.0))
        elif tag == "tint":
            c = linear_tint(c, max(0.0, min(1.0, val / 100000.0)))
        elif tag == "lumMod":
            c = _hsl_adjust(c, lum_mult=val / 100000.0)
        elif tag == "lumOff":
            c = _hsl_adjust(c, lum_add=val / 100000.0)
        elif tag == "satMod":
            c = _hsl_adjust(c, sat_mult=val / 100000.0)
        elif tag == "alpha":
            c = Color(c.r, c.g, c.b, c.a * max(0.0, min(1.0, val / 100000.0)))
    return c


# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------


@dataclass
class Fill:
    kind: str = "none"  # none, solid, gradient, image
    color: Optional[Color] = None
    stops: list[tuple[float, Color]] = field(default_factory=list)
    angle: float = 0.0
    image: Optional[bytes] = None
    mime: Optional[str] = None
    image_crop: tuple[float, float, float, float] = (0.0, 0.0, 0.0, 0.0)

    def is_none(self) -> bool:
        return self.kind == "none"

    def data_uri(self) -> str:
        if self.image is None or self.mime is None:
            return ""
        return "data:%s;base64,%s" % (
            self.mime,
            base64.b64encode(self.image).decode("ascii"),
        )

    def css(self) -> str:
        if self.kind == "solid" and self.color is not None:
            return self.color.css()
        if self.kind == "gradient" and self.stops:
            parts = []
            for pos, col in self.stops:
                parts.append("%s %.2f%%" % (col.css(), pos * 100.0))
            return "linear-gradient(%.1fdeg, %s)" % (self.angle, ", ".join(parts))
        if self.kind == "image":
            return "url(%r) center / 100%% 100%% no-repeat" % self.data_uri()
        return "transparent"


@dataclass
class Line:
    color: Optional[Color] = None
    width: int = 12700
    dash: Optional[str] = None
    cap: Optional[str] = None
    join: Optional[str] = None

    def active(self) -> bool:
        return self.color is not None and self.width > 0


@dataclass
class ShapeStyle:
    fill: Optional[Fill] = None
    line: Optional[Line] = None
    font_color: Optional[Color] = None
    font_family: Optional[str] = None


@dataclass
class Run:
    text: str
    size: float
    color: Color
    family: str
    bold: bool = False
    italic: bool = False
    underline: bool = False
    baseline: Optional[str] = None
    is_break: bool = False


@dataclass
class Para:
    runs: list[Run]
    align: str = "l"
    level: int = 0
    mar_l: int = 0
    indent: int = 0
    line_pct: Optional[float] = None
    line_pts: Optional[float] = None
    before_pts: Optional[float] = None
    after_pts: Optional[float] = None
    bullet: Optional[str] = None


@dataclass
class TextBody:
    paras: list[Para]
    l_ins: int = DEFAULT_INSETS[0]
    t_ins: int = DEFAULT_INSETS[1]
    r_ins: int = DEFAULT_INSETS[2]
    b_ins: int = DEFAULT_INSETS[3]
    anchor: str = "t"  # t, ctr, b
    wrap: str = "square"
    font_scale: float = 1.0
    ln_reduce: float = 0.0
    has_text: bool = False


@dataclass
class Xfrm:
    x: int
    y: int
    w: int
    h: int
    rot: float = 0.0
    flip_h: bool = False
    flip_v: bool = False


@dataclass
class TableCell:
    text: str
    paragraphs: list[list[str]]
    fill: Optional[Fill]
    grid_span: int = 1
    row_span: int = 1
    anchor: str = "t"


@dataclass
class Table:
    cols: list[int]
    rows: list[list[TableCell]]


@dataclass
class Shape:
    kind: str  # sp, pic, line, table, fallback
    shape_id: str
    name: str
    xfrm: Xfrm
    geom: str = "rect"
    av: dict[str, float] = field(default_factory=dict)
    fill: Optional[Fill] = None
    line: Optional[Line] = None
    text: Optional[TextBody] = None
    image: Optional[bytes] = None
    mime: Optional[str] = None
    image_crop: tuple[float, float, float, float] = (0.0, 0.0, 0.0, 0.0)
    table: Optional[Table] = None
    unsupported: Optional[str] = None
    fallback_label: Optional[str] = None
    order: int = 0

    def has_visible_geometry(self) -> bool:
        if self.kind in ("pic", "table", "line"):
            return True
        return bool(self.fill and not self.fill.is_none()) or bool(self.line and self.line.active())


@dataclass
class Warning:
    kind: str
    detail: str
    shape: Optional[str] = None


@dataclass
class Slide:
    index: int
    width: int
    height: int
    background: Optional[Fill]
    shapes: list[Shape]
    warnings: list[str] = field(default_factory=list)
    records: list[Warning] = field(default_factory=list)
    hidden: bool = False
    notes: list[str] = field(default_factory=list)

    @property
    def grade(self) -> str:
        kinds = {record.kind for record in self.records}
        if kinds & FROZEN_KINDS:
            return "frozen"
        if kinds & DEGRADED_KINDS:
            return "degraded"
        return "clean"

    @property
    def unsupported_names(self) -> list[str]:
        return [shape.name for shape in self.shapes if shape.unsupported]


@dataclass
class Deck:
    slides: list[Slide]
    width: int
    height: int
    source_name: str
    warnings: list[str] = field(default_factory=list)
    records: list[Warning] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Package / relationships
# ---------------------------------------------------------------------------


class Package:
    def __init__(self, path: Path):
        self.path = path
        try:
            self.zip = zipfile.ZipFile(path)
        except (zipfile.BadZipFile, OSError) as exc:
            raise ConversionError(f"not a readable .pptx (ZIP) file: {exc}") from exc
        self.names = set(self.zip.namelist())
        self._xml_cache: dict[str, ET.Element] = {}
        self._rels_cache: dict[str, dict[str, tuple[str, str]]] = {}

    def close(self) -> None:
        self.zip.close()

    def has(self, name: str) -> bool:
        return name in self.names

    def read(self, name: str) -> bytes:
        try:
            return self.zip.read(name)
        except KeyError as exc:
            raise ConversionError(f"missing package part: {name}") from exc

    def xml(self, name: str) -> ET.Element:
        if name not in self._xml_cache:
            try:
                self._xml_cache[name] = ET.fromstring(self.read(name))
            except ET.ParseError as exc:
                raise ConversionError(f"invalid XML in {name}: {exc}") from exc
        return self._xml_cache[name]

    def rels(self, part: str) -> dict[str, tuple[str, str]]:
        if part in self._rels_cache:
            return self._rels_cache[part]
        directory, filename = posixpath.split(part)
        rels_name = posixpath.join(directory, "_rels", filename + ".rels")
        result: dict[str, tuple[str, str]] = {}
        if self.has(rels_name):
            root = self.xml(rels_name)
            for rel in root.findall(qn("rel", "Relationship")):
                rid = rel.get("Id") or ""
                rtype = rel.get("Type") or ""
                target = rel.get("Target") or ""
                result[rid] = (rtype, self._resolve_target(part, target))
        self._rels_cache[part] = result
        return result

    @staticmethod
    def _resolve_target(part: str, target: str) -> str:
        if target.startswith("/"):
            return posixpath.normpath(target.lstrip("/"))
        base = posixpath.dirname(part)
        return posixpath.normpath(posixpath.join(base, target))

    def related(self, part: str, suffix: str) -> Optional[str]:
        for _rid, (rtype, target) in self.rels(part).items():
            if rtype.endswith(suffix):
                return target
        return None


# ---------------------------------------------------------------------------
# Theme and text styles
# ---------------------------------------------------------------------------


@dataclass
class FontSet:
    latin: str = ""
    ea: str = ""
    hans: str = ""

    def preferred(self) -> str:
        return self.ea or self.hans or self.latin


@dataclass
class LevelStyle:
    ppr: Optional[ET.Element] = None
    def_rpr: Optional[ET.Element] = None


@dataclass
class TextStyles:
    title: dict[int, LevelStyle] = field(default_factory=dict)
    body: dict[int, LevelStyle] = field(default_factory=dict)
    other: dict[int, LevelStyle] = field(default_factory=dict)

    def get(self, kind: str, level: int = 1) -> LevelStyle:
        table = {"title": self.title, "body": self.body, "other": self.other}[kind]
        if level in table:
            return table[level]
        if 1 in table:
            return table[1]
        return LevelStyle()


class Theme:
    def __init__(self, root: ET.Element):
        self.colors: dict[str, Color] = {}
        self.major = FontSet()
        self.minor = FontSet()
        self.fill_styles: list[ET.Element] = []
        self.line_styles: list[ET.Element] = []
        self.bg_fill_styles: list[ET.Element] = []
        self._parse(root)

    def _parse(self, root: ET.Element) -> None:
        elements = root.find(qn("a", "themeElements"))
        if elements is not None:
            clr_scheme = elements.find(qn("a", "clrScheme"))
            if clr_scheme is not None:
                for child in list(clr_scheme):
                    name = lname(child.tag)
                    srgb = child.find(qn("a", "srgbClr"))
                    sysc = child.find(qn("a", "sysClr"))
                    if srgb is not None:
                        self.colors[name] = hex_to_color(srgb.get("val", "000000"))
                    elif sysc is not None:
                        self.colors[name] = hex_to_color(sysc.get("lastClr", "000000"))
            font_scheme = elements.find(qn("a", "fontScheme"))
            if font_scheme is not None:
                major = font_scheme.find(qn("a", "majorFont"))
                minor = font_scheme.find(qn("a", "minorFont"))
                if major is not None:
                    self.major = self._parse_font(major)
                if minor is not None:
                    self.minor = self._parse_font(minor)
            fmt = elements.find(qn("a", "fmtScheme"))
            if fmt is not None:
                fs = fmt.find(qn("a", "fillStyleLst"))
                if fs is not None:
                    self.fill_styles = list(fs)
                ls = fmt.find(qn("a", "lnStyleLst"))
                if ls is not None:
                    self.line_styles = list(ls)
                bfs = fmt.find(qn("a", "bgFillStyleLst"))
                if bfs is not None:
                    self.bg_fill_styles = list(bfs)
        if not self.colors:
            self.colors = {
                "dk1": Color(0, 0, 0),
                "lt1": Color(255, 255, 255),
                "dk2": Color(14, 40, 65),
                "lt2": Color(232, 232, 232),
                "accent1": Color(21, 96, 130),
                "accent2": Color(233, 113, 50),
                "accent3": Color(25, 107, 36),
                "accent4": Color(15, 158, 213),
                "accent5": Color(160, 43, 147),
                "accent6": Color(78, 167, 46),
                "hlink": Color(70, 120, 134),
                "folHlink": Color(150, 96, 125),
            }

    @staticmethod
    def _parse_font(group: ET.Element) -> FontSet:
        latin = group.find(qn("a", "latin"))
        ea = group.find(qn("a", "ea"))
        scripts: dict[str, str] = {}
        for font in group.findall(qn("a", "font")):
            script = font.get("script")
            face = font.get("typeface")
            if script and face:
                scripts[script] = face
        return FontSet(
            latin=(latin.get("typeface") if latin is not None else "") or "",
            ea=(ea.get("typeface") if ea is not None else "") or "",
            hans=scripts.get("Hans") or scripts.get("Hant") or "",
        )

    def scheme_color(self, name: str, clr_map: dict[str, str]) -> Optional[Color]:
        key = clr_map.get(name, name)
        return self.colors.get(key)

    def resolve_color(
        self,
        color_el: Optional[ET.Element],
        clr_map: dict[str, str],
        ph_color: Optional[Color] = None,
    ) -> Optional[Color]:
        if color_el is None:
            return None
        tag = lname(color_el.tag)
        base: Optional[Color] = None
        if tag == "srgbClr":
            base = hex_to_color(color_el.get("val", "000000"))
        elif tag == "schemeClr":
            val = color_el.get("val", "")
            if val == "phClr":
                base = ph_color or Color(0, 0, 0)
            else:
                base = self.scheme_color(val, clr_map)
        elif tag == "sysClr":
            base = hex_to_color(color_el.get("lastClr", "000000"))
        elif tag == "prstClr":
            base = PRESET_COLORS.get(color_el.get("val", ""), Color(0, 0, 0))
        elif tag == "hslClr":
            hue = int_attr(color_el, "hue", 0) / 21600000.0
            sat = int_attr(color_el, "sat", 100000) / 100000.0
            lum = int_attr(color_el, "lum", 50000) / 100000.0
            r, g, b = colorsys.hls_to_rgb(hue, lum, sat)
            base = Color(r * 255.0, g * 255.0, b * 255.0)
        if base is None:
            base = Color(0, 0, 0)
        return apply_mods(base, color_el)

    def resolve_solid(self, parent: Optional[ET.Element], clr_map: dict[str, str],
                      ph_color: Optional[Color] = None) -> Optional[Color]:
        if parent is None:
            return None
        solid = parent.find(qn("a", "solidFill"))
        if solid is not None:
            parent = solid
        return self.resolve_color(first_color(parent), clr_map, ph_color)

    def font_by_ref(self, idx: str) -> FontSet:
        return self.major if idx == "major" else self.minor


DEFAULT_CLR_MAP = {
    "bg1": "lt1",
    "tx1": "dk1",
    "bg2": "lt2",
    "tx2": "dk2",
    "accent1": "accent1",
    "accent2": "accent2",
    "accent3": "accent3",
    "accent4": "accent4",
    "accent5": "accent5",
    "accent6": "accent6",
    "hlink": "hlink",
    "folHlink": "folHlink",
}


def parse_text_styles(master_root: ET.Element) -> TextStyles:
    styles = TextStyles()
    tx_styles = master_root.find(qn("p", "txStyles"))
    if tx_styles is None:
        return styles
    for key, style_name in (("title", "titleStyle"), ("body", "bodyStyle"), ("other", "otherStyle")):
        node = tx_styles.find(qn("p", style_name))
        if node is None:
            continue
        table: dict[int, LevelStyle] = {}
        for lvl in range(1, 10):
            ppr = node.find(qn("a", f"lvl{lvl}pPr"))
            if ppr is not None:
                table[lvl] = LevelStyle(ppr=ppr, def_rpr=ppr.find(qn("a", "defRPr")))
        setattr(styles, key, table)
    return styles


def parse_clr_map(master_root: ET.Element) -> dict[str, str]:
    clr_map = dict(DEFAULT_CLR_MAP)
    node = master_root.find(qn("p", "clrMap"))
    if node is not None:
        for key, value in node.attrib.items():
            clr_map[key] = value
    return clr_map


# ---------------------------------------------------------------------------
# Font helpers
# ---------------------------------------------------------------------------


FONT_ALIASES = {
    "微软雅黑": ["Microsoft YaHei", "微软雅黑", "PingFang SC", "Noto Sans CJK SC", "sans-serif"],
    "Microsoft YaHei": ["Microsoft YaHei", "微软雅黑", "PingFang SC", "Noto Sans CJK SC", "sans-serif"],
    "微软雅黑 Light": ["Microsoft YaHei Light", "Microsoft YaHei", "微软雅黑", "sans-serif"],
    "等线": ["DengXian", "等线", "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", "sans-serif"],
    "DengXian": ["DengXian", "等线", "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", "sans-serif"],
    "等线 Light": ["DengXian Light", "DengXian", "等线", "Microsoft YaHei", "sans-serif"],
    "宋体": ["SimSun", "宋体", "Songti SC", "Noto Serif CJK SC", "serif"],
    "SimSun": ["SimSun", "宋体", "Songti SC", "Noto Serif CJK SC", "serif"],
    "黑体": ["SimHei", "黑体", "Microsoft YaHei", "sans-serif"],
    "SimHei": ["SimHei", "黑体", "Microsoft YaHei", "sans-serif"],
    "Arial": ["Arial", "Helvetica Neue", "sans-serif"],
    "Calibri": ["Calibri", "Carlito", "Arial", "sans-serif"],
    "Times New Roman": ["Times New Roman", "Liberation Serif", "serif"],
}


def _family_token(name: str) -> Optional[str]:
    name = (name or "").strip()
    if not name or name.startswith("+"):
        return None
    if name.lower() in ("sans-serif", "serif", "monospace"):
        return name.lower()
    clean = name.replace('"', "").replace("\n", " ")
    return '"%s"' % clean


def family_tokens(name: str) -> list[str]:
    name = (name or "").strip()
    if not name:
        return []
    if name in FONT_ALIASES:
        tokens = [_family_token(item) for item in FONT_ALIASES[name]]
    else:
        tokens = [_family_token(name)]
    return [token for token in tokens if token]


def css_font(name: str) -> str:
    tokens = family_tokens(name)
    return ", ".join(tokens) if tokens else "sans-serif"


def font_css_from_set(fs: FontSet, fallback: str = "sans-serif") -> str:
    tokens: list[str] = []
    for name in (fs.ea, fs.hans, fs.latin):
        for token in family_tokens(name):
            if token not in tokens:
                tokens.append(token)
    if fallback not in tokens:
        tokens.append(fallback)
    return ", ".join(tokens) if tokens else fallback


# ---------------------------------------------------------------------------
# Background / fill / line parsing
# ---------------------------------------------------------------------------


def parse_fill(
    parent: Optional[ET.Element],
    theme: Theme,
    clr_map: dict[str, str],
    ph_color: Optional[Color] = None,
) -> Optional[Fill]:
    if parent is None:
        return None
    if parent.find(qn("a", "noFill")) is not None:
        return Fill(kind="none")
    solid = parent.find(qn("a", "solidFill"))
    if solid is not None:
        color = theme.resolve_solid(solid, clr_map, ph_color)
        if color is not None:
            return Fill(kind="solid", color=color)
    grad = parent.find(qn("a", "gradFill"))
    if grad is not None:
        stops: list[tuple[float, Color]] = []
        gs_list = grad.find(qn("a", "gsLst"))
        if gs_list is not None:
            for gs in gs_list.findall(qn("a", "gs")):
                pos = int_attr(gs, "pos", 0) / 100000.0
                col = theme.resolve_color(first_color(gs), clr_map, ph_color)
                if col is not None:
                    stops.append((pos, col))
        angle = 0.0
        lin = grad.find(qn("a", "lin"))
        if lin is not None:
            angle = (int_attr(lin, "ang", 0) / 60000.0 + 90.0) % 360.0
        if stops:
            return Fill(kind="gradient", stops=stops, angle=angle)
    blip = parent.find(qn("a", "blipFill"))
    if blip is not None:
        image, mime, crop = parse_blip(blip, None)
        if image is not None:
            return Fill(kind="image", image=image, mime=mime, image_crop=crop)
    return None


def parse_line(
    ln: Optional[ET.Element],
    theme: Theme,
    clr_map: dict[str, str],
    ph_color: Optional[Color] = None,
) -> Optional[Line]:
    if ln is None:
        return None
    width = int_attr(ln, "w", 12700)
    if ln.find(qn("a", "noFill")) is not None:
        return Line(color=None, width=width)
    color = theme.resolve_solid(ln, clr_map, ph_color)
    dash = None
    dash_node = ln.find(qn("a", "prstDash"))
    if dash_node is not None:
        dash = dash_node.get("val")
    cap = ln.get("cap")
    join = None
    for child in list(ln):
        if lname(child.tag) in ("round", "bevel", "miter"):
            join = lname(child.tag)
    return Line(color=color, width=width, dash=dash, cap=cap, join=join)


def parse_fill_from_style(
    style_el: ET.Element,
    theme: Theme,
    clr_map: dict[str, str],
    ref_color: Optional[Color],
) -> Optional[Fill]:
    tag = lname(style_el.tag)
    if tag == "solidFill":
        color = ref_color or theme.resolve_solid(style_el, clr_map)
        if color is not None:
            return Fill(kind="solid", color=color)
    elif tag == "gradFill":
        return parse_fill_fragment(style_el, theme, clr_map, ref_color)
    return None


def parse_fill_fragment(
    fragment: ET.Element,
    theme: Theme,
    clr_map: dict[str, str],
    ref_color: Optional[Color],
) -> Optional[Fill]:
    stops: list[tuple[float, Color]] = []
    gs_list = fragment.find(qn("a", "gsLst"))
    if gs_list is not None:
        for gs in gs_list.findall(qn("a", "gs")):
            pos = int_attr(gs, "pos", 0) / 100000.0
            col = theme.resolve_color(first_color(gs), clr_map, ref_color)
            if col is not None:
                stops.append((pos, col))
    angle = 0.0
    lin = fragment.find(qn("a", "lin"))
    if lin is not None:
        angle = (int_attr(lin, "ang", 0) / 60000.0 + 90.0) % 360.0
    if stops:
        return Fill(kind="gradient", stops=stops, angle=angle)
    return None


def parse_line_from_style(
    style_el: ET.Element,
    theme: Theme,
    clr_map: dict[str, str],
    ref_color: Optional[Color],
) -> Optional[Line]:
    width = int_attr(style_el, "w", 12700)
    color = ref_color or theme.resolve_solid(style_el, clr_map)
    dash_node = style_el.find(qn("a", "prstDash"))
    return Line(
        color=color,
        width=width,
        dash=(dash_node.get("val") if dash_node is not None else None),
        cap=style_el.get("cap"),
    )


def parse_style(sp: ET.Element, theme: Theme, clr_map: dict[str, str]) -> ShapeStyle:
    style_node = sp.find(qn("p", "style"))
    result = ShapeStyle()
    if style_node is None:
        return result

    fill_ref = style_node.find(qn("a", "fillRef"))
    if fill_ref is not None:
        idx = int_attr(fill_ref, "idx", 0)
        if idx <= 0:
            result.fill = Fill(kind="none")
        else:
            ref_color = theme.resolve_color(first_color(fill_ref), clr_map)
            if 0 < idx <= len(theme.fill_styles):
                result.fill = parse_fill_from_style(theme.fill_styles[idx - 1], theme, clr_map, ref_color)
            elif ref_color is not None:
                result.fill = Fill(kind="solid", color=ref_color)

    ln_ref = style_node.find(qn("a", "lnRef"))
    if ln_ref is not None:
        idx = int_attr(ln_ref, "idx", 0)
        if idx <= 0:
            result.line = Line(color=None)
        else:
            ref_color = theme.resolve_color(first_color(ln_ref), clr_map)
            if 0 < idx <= len(theme.line_styles):
                result.line = parse_line_from_style(theme.line_styles[idx - 1], theme, clr_map, ref_color)
            elif ref_color is not None:
                result.line = Line(color=ref_color)

    font_ref = style_node.find(qn("a", "fontRef"))
    if font_ref is not None:
        idx = font_ref.get("idx", "minor")
        fs = theme.font_by_ref(idx)
        result.font_family = font_css_from_set(fs)
        result.font_color = theme.resolve_color(first_color(font_ref), clr_map)
    return result


def parse_bg(
    bg: Optional[ET.Element],
    theme: Theme,
    clr_map: dict[str, str],
) -> Optional[Fill]:
    if bg is None:
        return None
    bg_pr = bg.find(qn("p", "bgPr"))
    if bg_pr is not None:
        fill = parse_fill(bg_pr, theme, clr_map)
        if fill is not None:
            return fill
        return None
    bg_ref = bg.find(qn("p", "bgRef"))
    if bg_ref is not None:
        idx = int_attr(bg_ref, "idx", 0)
        ref_color = theme.resolve_color(first_color(bg_ref), clr_map)
        style_el: Optional[ET.Element] = None
        if idx >= 1001 and (idx - 1001) < len(theme.bg_fill_styles):
            style_el = theme.bg_fill_styles[idx - 1001]
        elif 0 < idx <= len(theme.fill_styles):
            style_el = theme.fill_styles[idx - 1]
        if style_el is not None:
            tag = lname(style_el.tag)
            if tag == "solidFill":
                color = ref_color or theme.resolve_solid(style_el, clr_map)
                if color is not None:
                    return Fill(kind="solid", color=color)
            elif tag == "gradFill":
                return parse_fill_fragment(style_el, theme, clr_map, ref_color)
        if ref_color is not None:
            return Fill(kind="solid", color=ref_color)
    return None


# ---------------------------------------------------------------------------
# Media
# ---------------------------------------------------------------------------


def mime_for(name: str) -> str:
    ext = posixpath.splitext(name)[1].lower()
    return {
        ".png": "image/png",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".gif": "image/gif",
        ".bmp": "image/bmp",
        ".svg": "image/svg+xml",
        ".webp": "image/webp",
        ".tif": "image/tiff",
        ".tiff": "image/tiff",
    }.get(ext, "application/octet-stream")


def parse_blip(
    blip_fill: ET.Element,
    ctx: Optional["Ctx"],
) -> tuple[Optional[bytes], Optional[str], tuple[float, float, float, float]]:
    crop = (0.0, 0.0, 0.0, 0.0)
    src_rect = blip_fill.find(qn("a", "srcRect"))
    if src_rect is not None:
        crop = (
            int_attr(src_rect, "l", 0) / 100000.0,
            int_attr(src_rect, "t", 0) / 100000.0,
            int_attr(src_rect, "r", 0) / 100000.0,
            int_attr(src_rect, "b", 0) / 100000.0,
        )
    image = None
    mime = None
    blip = blip_fill.find(qn("a", "blip"))
    if blip is not None and ctx is not None:
        rid = blip.get(qn("r", "embed")) or blip.get(qn("r", "link"))
        if rid and rid in ctx.rels:
            target = ctx.rels[rid][1]
            if ctx.pkg.has(target):
                image = ctx.pkg.read(target)
                mime = mime_for(target)
    return image, mime, crop


# ---------------------------------------------------------------------------
# Geometry
# ---------------------------------------------------------------------------


def parse_xfrm(parent: Optional[ET.Element]) -> Optional[Xfrm]:
    if parent is None:
        return None
    xfrm = parent.find(qn("a", "xfrm"))
    if xfrm is None:
        # p:graphicFrame uses p:xfrm instead of a:xfrm.
        xfrm = parent.find(qn("p", "xfrm"))
    if xfrm is None:
        return None
    off = xfrm.find(qn("a", "off"))
    ext = xfrm.find(qn("a", "ext"))
    if off is None or ext is None:
        return None
    return Xfrm(
        x=int_attr(off, "x", 0),
        y=int_attr(off, "y", 0),
        w=int_attr(ext, "cx", 0),
        h=int_attr(ext, "cy", 0),
        rot=int_attr(xfrm, "rot", 0) / 60000.0,
        flip_h=(xfrm.get("flipH") == "1"),
        flip_v=(xfrm.get("flipV") == "1"),
    )


def parse_group_xfrm(grp: ET.Element) -> tuple[Optional[Xfrm], Optional[tuple[int, int, int, int]]]:
    grp_sp_pr = grp.find(qn("p", "grpSpPr"))
    if grp_sp_pr is None:
        return None, None
    xfrm = grp_sp_pr.find(qn("a", "xfrm"))
    if xfrm is None:
        return None, None
    off = xfrm.find(qn("a", "off"))
    ext = xfrm.find(qn("a", "ext"))
    ch_off = xfrm.find(qn("a", "chOff"))
    ch_ext = xfrm.find(qn("a", "chExt"))
    if off is None or ext is None:
        return None, None
    main = Xfrm(
        x=int_attr(off, "x", 0),
        y=int_attr(off, "y", 0),
        w=int_attr(ext, "cx", 0),
        h=int_attr(ext, "cy", 0),
        rot=int_attr(xfrm, "rot", 0) / 60000.0,
        flip_h=(xfrm.get("flipH") == "1"),
        flip_v=(xfrm.get("flipV") == "1"),
    )
    child = (
        int_attr(ch_off, "x", 0),
        int_attr(ch_off, "y", 0),
        int_attr(ch_ext, "cx", 0),
        int_attr(ch_ext, "cy", 0),
    )
    return main, child


def map_xfrm(child: Xfrm, group: Xfrm, ch: tuple[int, int, int, int]) -> Xfrm:
    ch_x, ch_y, ch_w, ch_h = ch
    if ch_w == 0 or ch_h == 0:
        return child
    sx = group.w / ch_w
    sy = group.h / ch_h
    return Xfrm(
        x=int(round(group.x + (child.x - ch_x) * sx)),
        y=int(round(group.y + (child.y - ch_y) * sy)),
        w=int(round(child.w * sx)),
        h=int(round(child.h * sy)),
        rot=child.rot + group.rot,
        flip_h=child.flip_h ^ group.flip_h,
        flip_v=child.flip_v ^ group.flip_v,
    )


def placeholder_key(sp: ET.Element) -> Optional[tuple[str, str]]:
    ph = sp.find(qn("p", "nvSpPr") + "/" + qn("p", "nvPr") + "/" + qn("p", "ph"))
    if ph is None:
        return None
    return (ph.get("type", "body"), ph.get("idx", "0"))


def find_placeholder(
    elements: Iterable[ET.Element],
    key: tuple[str, str],
) -> Optional[ET.Element]:
    ph_type, ph_idx = key
    fallback: Optional[ET.Element] = None
    for el in elements:
        el_key = placeholder_key(el)
        if el_key is None:
            continue
        if el_key == key:
            return el
        if el_key[0] == ph_type:
            fallback = fallback or el
    return fallback


# ---------------------------------------------------------------------------
# Text parsing
# ---------------------------------------------------------------------------


def font_from_rpr(
    rpr: Optional[ET.Element],
    theme: Theme,
    clr_map: dict[str, str],
    shape_style: ShapeStyle,
    fallback: FontSet,
) -> str:
    if rpr is not None:
        latin = rpr.find(qn("a", "latin"))
        ea = rpr.find(qn("a", "ea"))
        latin_name = latin.get("typeface") if latin is not None else ""
        ea_name = ea.get("typeface") if ea is not None else ""
        names = [n for n in (ea_name, latin_name) if n]
        if names:
            tokens: list[str] = []
            for name in names:
                if name.startswith("+"):
                    if name in ("+mj-lt", "+mj-ea"):
                        source = font_css_from_set(theme.major)
                    elif name in ("+mn-lt", "+mn-ea"):
                        source = font_css_from_set(theme.minor)
                    else:
                        source = font_css_from_set(fallback)
                    for token in re.findall(r'"[^"]*"|[^,\s]+', source):
                        if token not in tokens:
                            tokens.append(token)
                else:
                    for token in family_tokens(name):
                        if token not in tokens:
                            tokens.append(token)
            if tokens:
                return ", ".join(tokens)
    if shape_style.font_family:
        return shape_style.font_family
    return font_css_from_set(fallback)


def parse_text_body(
    tx_body: Optional[ET.Element],
    ph_type: Optional[str],
    theme: Theme,
    clr_map: dict[str, str],
    shape_style: ShapeStyle,
    tx_styles: TextStyles,
    ctx: "Ctx",
) -> Optional[TextBody]:
    if tx_body is None:
        return None
    body_pr = tx_body.find(qn("a", "bodyPr"))
    l_ins = int_attr(body_pr, "lIns", DEFAULT_INSETS[0])
    t_ins = int_attr(body_pr, "tIns", DEFAULT_INSETS[1])
    r_ins = int_attr(body_pr, "rIns", DEFAULT_INSETS[2])
    b_ins = int_attr(body_pr, "bIns", DEFAULT_INSETS[3])
    anchor = body_pr.get("anchor", "t") if body_pr is not None else "t"
    wrap = body_pr.get("wrap", "square") if body_pr is not None else "square"
    font_scale = 1.0
    ln_reduce = 0.0
    vert = None
    if body_pr is not None:
        vert = body_pr.get("vert")
        if vert and vert not in ("horz", "horzEx"):
            ctx.warn(None, "vertical-text", "vertical text is rendered horizontally")
        norm = body_pr.find(qn("a", "normAutofit"))
        if norm is not None:
            font_scale = int_attr(norm, "fontScale", 100000) / 100000.0
            ln_reduce = int_attr(norm, "lnSpcReduction", 0) / 100000.0

    if ph_type in ("title", "ctrTitle"):
        style_kind = "title"
    elif ph_type in ("body", "subTitle", "obj"):
        style_kind = "body"
    else:
        style_kind = "other"

    paras: list[Para] = []
    has_text = False
    auto_numbers: dict[int, int] = {}

    for p in tx_body.findall(qn("a", "p")):
        ppr = p.find(qn("a", "pPr"))
        level = int_attr(ppr, "lvl", 0) if ppr is not None else 0
        level_style = tx_styles.get(style_kind, level + 1)
        level_ppr = level_style.ppr
        level_rpr = level_style.def_rpr

        align = (ppr.get("algn") if ppr is not None else None) or (
            level_ppr.get("algn") if level_ppr is not None else None
        ) or "l"
        mar_l = int_attr(ppr, "marL", int_attr(level_ppr, "marL", 0))
        indent = int_attr(ppr, "indent", int_attr(level_ppr, "indent", 0))

        line_pct = line_pts = before_pts = after_pts = None
        for source in (ppr, level_ppr):
            if source is None:
                continue
            if line_pct is None and line_pts is None:
                ln_spc = source.find(qn("a", "lnSpc"))
                if ln_spc is not None:
                    pct = ln_spc.find(qn("a", "spcPct"))
                    pts = ln_spc.find(qn("a", "spcPts"))
                    if pct is not None:
                        line_pct = int_attr(pct, "val", 100000) / 100000.0
                    elif pts is not None:
                        line_pts = int_attr(pts, "val", 0) / 100.0
            if before_pts is None:
                spc = source.find(qn("a", "spcBef"))
                if spc is not None:
                    pts = spc.find(qn("a", "spcPts"))
                    if pts is not None:
                        before_pts = int_attr(pts, "val", 0) / 100.0
            if after_pts is None:
                spc = source.find(qn("a", "spcAft"))
                if spc is not None:
                    pts = spc.find(qn("a", "spcPts"))
                    if pts is not None:
                        after_pts = int_attr(pts, "val", 0) / 100.0

        bullet = None
        bullet_sources = (ppr, level_ppr)
        for source in bullet_sources:
            if source is None:
                continue
            if source.find(qn("a", "buNone")) is not None:
                bullet = None
                break
            bu_char = source.find(qn("a", "buChar"))
            if bu_char is not None:
                bullet = bu_char.get("char", "•")
                break
            bu_auto = source.find(qn("a", "buAutoNum"))
            if bu_auto is not None:
                auto_numbers[level] = auto_numbers.get(level, 0) + 1
                bullet = "%d." % auto_numbers[level]
                break

        runs: list[Run] = []
        for child in list(p):
            tag = lname(child.tag)
            if tag == "r":
                rpr = child.find(qn("a", "rPr"))
                text_node = child.find(qn("a", "t"))
                text = text_node.text if text_node is not None and text_node.text else ""
                if not text:
                    continue
                has_text = True
                run = resolve_run(rpr, ppr, level_rpr, text, theme, clr_map, shape_style, font_scale)
                runs.append(run)
            elif tag == "br":
                runs.append(
                    Run(
                        text="\n",
                        size=18.0,
                        color=theme.scheme_color("tx1", clr_map) or Color(0, 0, 0),
                        family=font_css_from_set(theme.minor),
                        is_break=True,
                    )
                )
            elif tag == "fld":
                text_node = child.find(qn("a", "t"))
                text = text_node.text if text_node is not None and text_node.text else ""
                rpr = child.find(qn("a", "rPr"))
                if text:
                    has_text = True
                    runs.append(resolve_run(rpr, ppr, level_rpr, text, theme, clr_map, shape_style, font_scale))

        if not runs:
            # Keep an empty paragraph so vertical rhythm matches the source.
            default_size = _size_from_rpr(level_rpr) or 18.0
            default_color = (
                theme.resolve_solid(level_rpr, clr_map)
                if level_rpr is not None
                else None
            ) or shape_style.font_color or theme.scheme_color("tx1", clr_map) or Color(0, 0, 0)
            default_family = font_from_rpr(level_rpr, theme, clr_map, shape_style, theme.minor)
            runs.append(
                Run(
                    text="",
                    size=default_size * font_scale,
                    color=default_color,
                    family=default_family,
                )
            )

        paras.append(
            Para(
                runs=runs,
                align=_align_to_css(align),
                level=level,
                mar_l=mar_l,
                indent=indent,
                line_pct=line_pct,
                line_pts=line_pts,
                before_pts=before_pts,
                after_pts=after_pts,
                bullet=bullet,
            )
        )

    return TextBody(
        paras=paras,
        l_ins=l_ins,
        t_ins=t_ins,
        r_ins=r_ins,
        b_ins=b_ins,
        anchor=anchor,
        wrap=wrap,
        font_scale=font_scale,
        ln_reduce=ln_reduce,
        has_text=has_text,
    )


def _size_from_rpr(rpr: Optional[ET.Element]) -> Optional[float]:
    if rpr is None:
        return None
    sz = rpr.get("sz")
    if sz is None:
        return None
    try:
        return int(sz) / 100.0
    except ValueError:
        return None


def _align_to_css(algn: str) -> str:
    return {"l": "left", "ctr": "center", "r": "right", "just": "justify", "dist": "justify"}.get(
        algn, "left"
    )


def resolve_run(
    rpr: Optional[ET.Element],
    ppr: Optional[ET.Element],
    level_rpr: Optional[ET.Element],
    text: str,
    theme: Theme,
    clr_map: dict[str, str],
    shape_style: ShapeStyle,
    font_scale: float,
) -> Run:
    def_rpr = ppr.find(qn("a", "defRPr")) if ppr is not None else None

    size = _size_from_rpr(rpr)
    if size is None:
        size = _size_from_rpr(def_rpr)
    if size is None:
        size = _size_from_rpr(level_rpr)
    if size is None:
        size = 18.0
    size *= font_scale

    bold = bool_attr(rpr, "b")
    if bold is None:
        bold = bool_attr(def_rpr, "b")
    if bold is None:
        bold = bool_attr(level_rpr, "b") or False

    italic = bool_attr(rpr, "i")
    if italic is None:
        italic = bool_attr(def_rpr, "i")
    if italic is None:
        italic = bool_attr(level_rpr, "i") or False

    underline = False
    for source in (rpr, def_rpr, level_rpr):
        if source is not None and source.get("u") not in (None, "none"):
            underline = True
            break

    color: Optional[Color] = None
    for source in (rpr, def_rpr):
        if source is not None:
            color = theme.resolve_solid(source, clr_map)
            if color is not None:
                break
    if color is None:
        color = shape_style.font_color
    if color is None:
        color = theme.resolve_solid(level_rpr, clr_map)
    if color is None:
        color = theme.scheme_color("tx1", clr_map) or Color(0, 0, 0)

    family = font_from_rpr(rpr, theme, clr_map, shape_style, theme.minor)
    # If the run has no explicit font, prefer the level default before the
    # shape style only when the shape style is absent.
    if rpr is None or (rpr.find(qn("a", "latin")) is None and rpr.find(qn("a", "ea")) is None):
        if shape_style.font_family is None and level_rpr is not None:
            family = font_from_rpr(level_rpr, theme, clr_map, ShapeStyle(), theme.minor)

    baseline = None
    if rpr is not None:
        base = rpr.get("baseline")
        if base:
            try:
                value = int(base)
                baseline = "super" if value > 0 else "sub"
            except ValueError:
                baseline = None

    return Run(
        text=text,
        size=size,
        color=color,
        family=family,
        bold=bool(bold),
        italic=bool(italic),
        underline=underline,
        baseline=baseline,
    )


# ---------------------------------------------------------------------------
# Shape parsing
# ---------------------------------------------------------------------------


SUPPORTED_GEOMS = {
    "rect",
    "roundRect",
    "ellipse",
    "line",
    "straightConnector1",
    "wedgeRectCallout",
}


@dataclass
class Ctx:
    pkg: Package
    theme: Theme
    clr_map: dict[str, str]
    tx_styles: TextStyles
    part: str
    rels: dict[str, tuple[str, str]]
    warnings: list[str]
    slide_index: int
    records: list[Warning] = field(default_factory=list)

    def warn(self, name: Optional[str], kind: str, detail: str) -> None:
        where = f"slide {self.slide_index}"
        if name:
            where += f', shape "{name}"'
        self.warnings.append(f"{where}: {kind} - {detail}")
        self.records.append(Warning(kind=kind, detail=detail, shape=name))


def parse_prst_geom(sp_pr: Optional[ET.Element]) -> tuple[str, dict[str, float]]:
    if sp_pr is None:
        return "rect", {}
    prst = sp_pr.find(qn("a", "prstGeom"))
    if prst is None:
        return "rect", {}
    geom = prst.get("prst", "rect")
    av: dict[str, float] = {}
    av_list = prst.find(qn("a", "avLst"))
    if av_list is not None:
        for gd in av_list.findall(qn("a", "gd")):
            name = gd.get("name")
            fmla = gd.get("fmla", "")
            if name and fmla.startswith("val "):
                try:
                    av[name] = float(fmla.split()[1])
                except (ValueError, IndexError):
                    pass
    return geom, av


def parse_shape(
    el: ET.Element,
    ctx: Ctx,
    xfrm_override: Optional[Xfrm] = None,
    placeholder_source: Optional[ET.Element] = None,
) -> Optional[Shape]:
    tag = lname(el.tag)
    if tag == "sp":
        return parse_sp(el, ctx, xfrm_override, placeholder_source)
    if tag == "pic":
        return parse_pic(el, ctx, xfrm_override)
    if tag == "cxnSp":
        return parse_cxn(el, ctx, xfrm_override)
    if tag == "graphicFrame":
        return parse_graphic_frame(el, ctx, xfrm_override)
    return None


def shape_identity(el: ET.Element) -> tuple[str, str]:
    c_nv_pr = el.find(".//" + qn("p", "cNvPr"))
    if c_nv_pr is None:
        return "0", ""
    return c_nv_pr.get("id", "0"), c_nv_pr.get("name", "")


def parse_sp(
    el: ET.Element,
    ctx: Ctx,
    xfrm_override: Optional[Xfrm] = None,
    placeholder_source: Optional[ET.Element] = None,
) -> Optional[Shape]:
    sp_pr = el.find(qn("p", "spPr"))
    xfrm = xfrm_override or parse_xfrm(sp_pr)
    if xfrm is None and placeholder_source is not None:
        xfrm = parse_xfrm(placeholder_source.find(qn("p", "spPr")))
    if xfrm is None:
        shape_id, name = shape_identity(el)
        if placeholder_key(el) is not None:
            return None
        ctx.warn(name, "missing-transform", "shape has no position and was skipped")
        return None

    geom, av = parse_prst_geom(sp_pr)
    style = parse_style(el, ctx.theme, ctx.clr_map)

    fill = parse_fill(sp_pr, ctx.theme, ctx.clr_map)
    line = parse_line(
        sp_pr.find(qn("a", "ln")) if sp_pr is not None else None,
        ctx.theme,
        ctx.clr_map,
    )
    if fill is None:
        fill = style.fill
    if line is None:
        line = style.line

    shape_id, name = shape_identity(el)
    ph = placeholder_key(el)
    ph_type = ph[0] if ph else None
    text = parse_text_body(
        el.find(qn("p", "txBody")),
        ph_type,
        ctx.theme,
        ctx.clr_map,
        style,
        ctx.tx_styles,
        ctx,
    )

    unsupported = None
    fallback_label = None
    if geom not in SUPPORTED_GEOMS:
        unsupported = geom
        ctx.warn(name, "unsupported-preset", f'"{geom}" is rendered as a bbox fallback')
        fallback_label = geom

    return Shape(
        kind="sp",
        shape_id=shape_id,
        name=name,
        xfrm=xfrm,
        geom=geom,
        av=av,
        fill=fill,
        line=line,
        text=text,
        unsupported=unsupported,
        fallback_label=fallback_label,
    )


def parse_pic(el: ET.Element, ctx: Ctx, xfrm_override: Optional[Xfrm] = None) -> Optional[Shape]:
    sp_pr = el.find(qn("p", "spPr"))
    xfrm = xfrm_override or parse_xfrm(sp_pr)
    if xfrm is None:
        shape_id, name = shape_identity(el)
        ctx.warn(name, "missing-transform", "picture has no position and was skipped")
        return None
    blip_fill = el.find(qn("p", "blipFill"))
    image = None
    mime = None
    crop = (0.0, 0.0, 0.0, 0.0)
    if blip_fill is not None:
        image, mime, crop = parse_blip(blip_fill, ctx)
    style = parse_style(el, ctx.theme, ctx.clr_map)
    line = parse_line(
        sp_pr.find(qn("a", "ln")) if sp_pr is not None else None,
        ctx.theme,
        ctx.clr_map,
    )
    if line is None:
        line = style.line
    shape_id, name = shape_identity(el)
    if image is None:
        ctx.warn(name, "missing-image", "picture has no embedded image; rendered as a placeholder")
    return Shape(
        kind="pic",
        shape_id=shape_id,
        name=name,
        xfrm=xfrm,
        fill=None,
        line=line,
        image=image,
        mime=mime,
        image_crop=crop,
        unsupported=None if image is not None else "image",
        fallback_label=None if image is not None else "picture",
    )


def parse_cxn(el: ET.Element, ctx: Ctx, xfrm_override: Optional[Xfrm] = None) -> Optional[Shape]:
    sp_pr = el.find(qn("p", "spPr"))
    xfrm = xfrm_override or parse_xfrm(sp_pr)
    if xfrm is None:
        return None
    style = parse_style(el, ctx.theme, ctx.clr_map)
    line = parse_line(
        sp_pr.find(qn("a", "ln")) if sp_pr is not None else None,
        ctx.theme,
        ctx.clr_map,
    )
    if line is None:
        line = style.line
    geom, av = parse_prst_geom(sp_pr)
    shape_id, name = shape_identity(el)
    if line is None or not line.active():
        line = Line(color=Color(0, 0, 0), width=12700)
    return Shape(
        kind="line",
        shape_id=shape_id,
        name=name,
        xfrm=xfrm,
        geom=geom if geom in SUPPORTED_GEOMS else "line",
        av=av,
        line=line,
    )


def parse_graphic_frame(
    el: ET.Element,
    ctx: Ctx,
    xfrm_override: Optional[Xfrm] = None,
) -> Optional[Shape]:
    xfrm = xfrm_override or parse_xfrm(el)
    shape_id, name = shape_identity(el)
    if xfrm is None:
        ctx.warn(name, "missing-transform", "graphic frame has no position and was skipped")
        return None
    graphic = el.find(qn("a", "graphic"))
    data = graphic.find(qn("a", "graphicData")) if graphic is not None else None
    uri = data.get("uri", "") if data is not None else ""
    table_el = data.find(qn("a", "tbl")) if data is not None else None
    if table_el is not None:
        table = parse_table(table_el, ctx)
        return Shape(
            kind="table",
            shape_id=shape_id,
            name=name,
            xfrm=xfrm,
            table=table,
        )
    ctx.warn(name, "unsupported-graphic-frame", f'"{uri or "unknown"}" is rendered as a bbox fallback')
    return Shape(
        kind="fallback",
        shape_id=shape_id,
        name=name,
        xfrm=xfrm,
        unsupported=uri or "graphicFrame",
        fallback_label="chart" if "chart" in uri else "graphic",
    )


def parse_table(tbl: ET.Element, ctx: Ctx) -> Table:
    cols: list[int] = []
    grid = tbl.find(qn("a", "tblGrid"))
    if grid is not None:
        for col in grid.findall(qn("a", "gridCol")):
            cols.append(int_attr(col, "w", 0))
    rows: list[list[TableCell]] = []
    for tr in tbl.findall(qn("a", "tr")):
        row: list[TableCell] = []
        for tc in tr.findall(qn("a", "tc")):
            tc_pr = tc.find(qn("a", "tcPr"))
            fill = parse_fill(tc_pr, ctx.theme, ctx.clr_map) if tc_pr is not None else None
            anchor = tc_pr.get("anchor", "t") if tc_pr is not None else "t"
            paragraphs: list[list[str]] = []
            tx_body = tc.find(qn("a", "txBody"))
            if tx_body is not None:
                for p in tx_body.findall(qn("a", "p")):
                    texts = [
                        (t.text or "")
                        for t in p.findall(qn("a", "r") + "/" + qn("a", "t"))
                    ]
                    paragraphs.append(texts)
            text = "\n".join("".join(parts) for parts in paragraphs)
            row.append(
                TableCell(
                    text=text,
                    paragraphs=paragraphs,
                    fill=fill,
                    grid_span=int_attr(tc, "gridSpan", 1),
                    row_span=int_attr(tc, "rowSpan", 1),
                    anchor=anchor,
                )
            )
        rows.append(row)
    if not cols and rows:
        cols = [10800000 // max(1, len(rows[0]))] * len(rows[0])
    return Table(cols=cols, rows=rows)


def parse_slide_shapes(
    sp_tree: ET.Element,
    ctx: Ctx,
    layout_elements: list[ET.Element],
    master_elements: list[ET.Element],
) -> list[Shape]:
    shapes: list[Shape] = []
    for child in list(sp_tree):
        tag = lname(child.tag)
        if tag == "sp":
            ph = placeholder_key(child)
            source = None
            if ph is not None:
                source = find_placeholder(layout_elements, ph) or find_placeholder(master_elements, ph)
            shape = parse_shape(child, ctx, placeholder_source=source)
            if shape is not None:
                shapes.append(shape)
        elif tag == "grpSp":
            shapes.extend(parse_group(child, ctx, layout_elements, master_elements))
        elif tag in ("pic", "cxnSp", "graphicFrame"):
            shape = parse_shape(child, ctx)
            if shape is not None:
                shapes.append(shape)
    for index, shape in enumerate(shapes):
        shape.order = index
    return shapes


def parse_group(
    grp: ET.Element,
    ctx: Ctx,
    layout_elements: list[ET.Element],
    master_elements: list[ET.Element],
) -> list[Shape]:
    group_xfrm, child_xfrm = parse_group_xfrm(grp)
    if group_xfrm is not None and group_xfrm.rot:
        ctx.warn(None, "group-rotation", "group rotation is approximated")
    shapes: list[Shape] = []
    for child in list(grp):
        tag = lname(child.tag)
        if tag in ("nvGrpSpPr", "grpSpPr"):
            continue
        child_override = None
        if group_xfrm is not None and child_xfrm is not None:
            if tag in ("sp", "pic", "cxnSp", "graphicFrame"):
                raw = parse_xfrm(child.find(qn("p", "spPr"))) or parse_xfrm(child)
                if raw is not None:
                    child_override = map_xfrm(raw, group_xfrm, child_xfrm)
        if tag == "grpSp":
            shapes.extend(parse_group(child, ctx, layout_elements, master_elements))
        else:
            ph = placeholder_key(child) if tag == "sp" else None
            source = None
            if ph is not None:
                source = find_placeholder(layout_elements, ph) or find_placeholder(master_elements, ph)
            shape = parse_shape(child, ctx, xfrm_override=child_override, placeholder_source=source)
            if shape is not None:
                shapes.append(shape)
    return shapes


# ---------------------------------------------------------------------------
# Slide construction
# ---------------------------------------------------------------------------


def non_placeholder_shapes(sp_tree: ET.Element) -> list[ET.Element]:
    result: list[ET.Element] = []
    for child in list(sp_tree):
        if lname(child.tag) != "sp":
            continue
        if placeholder_key(child) is not None:
            continue
        result.append(child)
    return result


def all_sp_shapes(sp_tree: ET.Element) -> list[ET.Element]:
    return [child for child in list(sp_tree) if lname(child.tag) == "sp"]


def plain_notes_paragraph(paragraph: ET.Element) -> str:
    """Flatten one notes paragraph to text; a:br stays a soft line break."""
    chunks: list[str] = []

    def walk(node: ET.Element) -> None:
        for child in node:
            if child.tag == qn("a", "t"):
                chunks.append(child.text or "")
            elif child.tag == qn("a", "br"):
                chunks.append("\n")
            else:
                walk(child)

    walk(paragraph)
    return "".join(chunks)


def parse_notes(pkg: Package, slide_path: str) -> list[str]:
    """Speaker notes as plain paragraphs, in page order.

    Only the notes slide's body placeholder is read. Slide numbers, headers,
    footers, pictures and tables on the notes page are not note text. A deck
    with no notes, or with an empty body, yields no paragraphs.
    """
    notes_path = pkg.related(slide_path, "/notesSlide")
    if notes_path is None:
        return []
    notes_root = pkg.xml(notes_path)
    sp_tree = notes_root.find(qn("p", "cSld") + "/" + qn("p", "spTree"))
    if sp_tree is None:
        return []
    paragraphs: list[str] = []
    for sp in sp_tree.findall(qn("p", "sp")):
        placeholder = sp.find(
            qn("p", "nvSpPr") + "/" + qn("p", "nvPr") + "/" + qn("p", "ph")
        )
        if placeholder is None or placeholder.get("type") != "body":
            continue
        tx_body = sp.find(qn("p", "txBody"))
        if tx_body is None:
            continue
        for paragraph in tx_body.findall(qn("a", "p")):
            paragraphs.append(plain_notes_paragraph(paragraph))
    if not any(text.strip() for text in paragraphs):
        return []
    return paragraphs


def build_slide(
    pkg: Package,
    slide_path: str,
    slide_index: int,
    index: int,
    slide_size: tuple[int, int],
) -> Slide:
    slide_root = pkg.xml(slide_path)
    slide_rels = pkg.rels(slide_path)
    layout_path = pkg.related(slide_path, "/slideLayout")
    if layout_path is None:
        raise ConversionError(f"slide {index} has no slide layout")
    layout_root = pkg.xml(layout_path)
    master_path = pkg.related(layout_path, "/slideMaster")
    if master_path is None:
        raise ConversionError(f"slide {index} has no slide master")
    master_root = pkg.xml(master_path)
    theme_path = pkg.related(master_path, "/theme")
    if theme_path is None:
        raise ConversionError(f"master {master_path} has no theme")
    theme = Theme(pkg.xml(theme_path))
    clr_map = parse_clr_map(master_root)
    tx_styles = parse_text_styles(master_root)

    warnings: list[str] = []
    records: list[Warning] = []
    master_ctx = Ctx(pkg, theme, clr_map, tx_styles, master_path, pkg.rels(master_path), warnings, index, records)
    layout_ctx = Ctx(pkg, theme, clr_map, tx_styles, layout_path, pkg.rels(layout_path), warnings, index, records)
    slide_ctx = Ctx(pkg, theme, clr_map, tx_styles, slide_path, slide_rels, warnings, index, records)

    master_sp_tree = master_root.find(qn("p", "cSld") + "/" + qn("p", "spTree"))
    layout_sp_tree = layout_root.find(qn("p", "cSld") + "/" + qn("p", "spTree"))
    slide_sp_tree = slide_root.find(qn("p", "cSld") + "/" + qn("p", "spTree"))
    if slide_sp_tree is None:
        raise ConversionError(f"slide {index} has no shape tree")

    master_elements = all_sp_shapes(master_sp_tree) if master_sp_tree is not None else []
    layout_elements = all_sp_shapes(layout_sp_tree) if layout_sp_tree is not None else []

    layout_bg = parse_bg(layout_root.find(qn("p", "cSld") + "/" + qn("p", "bg")), theme, clr_map)
    master_bg = parse_bg(master_root.find(qn("p", "cSld") + "/" + qn("p", "bg")), theme, clr_map)
    slide_bg = parse_bg(slide_root.find(qn("p", "cSld") + "/" + qn("p", "bg")), theme, clr_map)
    background = slide_bg or layout_bg or master_bg or Fill(kind="solid", color=Color(255, 255, 255))

    shapes: list[Shape] = []
    if master_sp_tree is not None:
        for el in non_placeholder_shapes(master_sp_tree):
            shape = parse_shape(el, master_ctx)
            if shape is not None:
                shapes.append(shape)
    if layout_sp_tree is not None:
        for el in non_placeholder_shapes(layout_sp_tree):
            shape = parse_shape(el, layout_ctx)
            if shape is not None:
                shapes.append(shape)
    shapes.extend(parse_slide_shapes(slide_sp_tree, slide_ctx, layout_elements, master_elements))
    for order, shape in enumerate(shapes):
        shape.order = order

    return Slide(
        index=index,
        width=slide_size[0],
        height=slide_size[1],
        background=background,
        shapes=shapes,
        warnings=warnings,
        records=records,
        notes=parse_notes(pkg, slide_path),
    )


# ---------------------------------------------------------------------------
# HTML rendering
# ---------------------------------------------------------------------------


def fmt(value: float) -> str:
    return ("%.4f" % value).rstrip("0").rstrip(".")


def svg_paint(fill: Optional[Fill], line: Optional[Line], shape_id: str, scale: float) -> tuple[str, str, str]:
    """Return (defs, fill_attr, stroke_attr)."""
    defs = ""
    fill_attr = 'fill="none"'
    if fill is not None and fill.kind == "solid" and fill.color is not None:
        fill_attr = 'fill="%s"' % fill.color.hex()
        if fill.color.a < 0.999:
            fill_attr += ' fill-opacity="%.4f"' % fill.color.a
    elif fill is not None and fill.kind == "gradient" and fill.stops:
        gid = "g" + re.sub(r"[^A-Za-z0-9_-]", "", shape_id or "s")
        stops = "".join(
            '<stop offset="%.2f%%" stop-color="%s" stop-opacity="%.4f"/>'
            % (pos * 100.0, col.hex(), col.a)
            for pos, col in fill.stops
        )
        defs = (
            '<defs><linearGradient id="%s" x1="0%%" y1="0%%" x2="100%%" y2="100%%">%s</linearGradient></defs>'
            % (gid, stops)
        )
        fill_attr = 'fill="url(#%s)"' % gid
    stroke_attr = 'stroke="none"'
    if line is not None and line.active() and line.color is not None:
        width = line.width * scale
        stroke_attr = 'stroke="%s" stroke-width="%s" stroke-linejoin="round"' % (
            line.color.hex(),
            fmt(width),
        )
        if line.color.a < 0.999:
            stroke_attr += ' stroke-opacity="%.4f"' % line.color.a
        dash_map = {
            "solid": None,
            "dash": "4 3",
            "dashDot": "4 3 1 3",
            "dot": "1 3",
            "lgDash": "8 3",
            "lgDashDot": "8 3 1 3",
            "sysDash": "3 1",
            "sysDot": "1 1",
        }
        dash = dash_map.get(line.dash or "")
        if dash:
            stroke_attr += ' stroke-dasharray="%s"' % dash
    return defs, fill_attr, stroke_attr


def shape_type(shape: Shape) -> str:
    """Coarse shape class used by consumers that must not guess from geometry."""
    if shape.kind == "pic":
        return "picture"
    if shape.kind == "table":
        return "table"
    if shape.kind == "fallback":
        return "graphicframe"
    if shape.kind == "line":
        return "shape"
    if shape.text is not None and shape.text.has_text and not shape.has_visible_geometry():
        return "text"
    return "shape"


def render_shape(shape: Shape, scale: float) -> str:
    xfrm = shape.xfrm
    left = xfrm.x * scale
    top = xfrm.y * scale
    width = xfrm.w * scale
    height = xfrm.h * scale
    if width <= 0 or height <= 0:
        return ""
    style = [
        f"left:{fmt(left)}px",
        f"top:{fmt(top)}px",
        f"width:{fmt(width)}px",
        f"height:{fmt(height)}px",
    ]
    if xfrm.rot:
        style.append(f"transform:rotate({fmt(xfrm.rot)}deg)")
        style.append("transform-origin:center center")
    attrs = [
        f'class="shape shape-{shape.kind}"',
        f'data-shape-id="{html_mod.escape(shape.shape_id)}"',
        f'data-shape-name="{html_mod.escape(shape.name)}"',
        f'data-shape-type="{shape_type(shape)}"',
        f'style="{html_mod.escape(";".join(style), quote=True)}"',
    ]
    if shape.unsupported:
        attrs.append(f'data-unsupported="{html_mod.escape(shape.unsupported)}"')

    inner_parts: list[str] = []
    if shape.kind == "pic":
        inner_parts.append(render_picture(shape, width, height, scale))
    elif shape.kind == "table":
        inner_parts.append(render_table(shape))
    elif shape.kind == "fallback":
        inner_parts.append(
            '<div class="fallback" style="position:absolute;inset:0;border:1px dashed #8a8a8a;'
            'background:rgba(128,128,128,.08);color:#555;font:12px sans-serif;'
            'display:flex;align-items:center;justify-content:center;text-align:center;">'
            + html_mod.escape(shape.fallback_label or "unsupported")
            + "</div>"
        )
    elif shape.kind == "line" or shape.geom in ("line", "straightConnector1"):
        inner_parts.append(render_line(shape, width, height, scale))
    else:
        if shape.unsupported:
            inner_parts.append(
                '<div class="fallback" style="position:absolute;inset:0;border:1px dashed #b0b0b0;'
                'background:rgba(128,128,128,.05);"></div>'
            )
        elif shape.has_visible_geometry():
            inner_parts.append(render_geometry(shape, width, height, scale))
    if shape.text is not None and shape.text.has_text:
        inner_parts.append(render_text(shape, scale))

    return '<div %s>%s</div>' % (" ".join(attrs), "".join(inner_parts))


def render_geometry(shape: Shape, width: float, height: float, scale: float) -> str:
    defs, fill_attr, stroke_attr = svg_paint(shape.fill, shape.line, shape.shape_id, scale)
    geom = shape.geom
    body = ""
    if geom == "rect":
        body = '<rect x="0" y="0" width="%s" height="%s" shape-rendering="crispEdges" %s %s/>' % (
            fmt(width), fmt(height), fill_attr, stroke_attr
        )
    elif geom == "roundRect":
        adj = shape.av.get("adj", 16667.0) / 100000.0
        radius = min(width, height) * max(0.0, min(0.5, adj))
        body = '<rect x="0" y="0" width="%s" height="%s" rx="%s" ry="%s" %s %s/>' % (
            fmt(width), fmt(height), fmt(radius), fmt(radius), fill_attr, stroke_attr
        )
    elif geom == "ellipse":
        body = '<ellipse cx="%s" cy="%s" rx="%s" ry="%s" %s %s/>' % (
            fmt(width / 2), fmt(height / 2), fmt(width / 2), fmt(height / 2), fill_attr, stroke_attr
        )
    elif geom == "wedgeRectCallout":
        adj1 = shape.av.get("adj1", -20833.0) / 100000.0
        adj2 = shape.av.get("adj2", 62500.0) / 100000.0
        tip_x = width * (0.5 + adj1)
        tip_y = height * (0.5 + adj2)
        half_base = width * 0.1
        x1 = max(0.0, min(width, tip_x - half_base))
        x2 = max(0.0, min(width, tip_x + half_base))
        body = (
            '<path d="M 0 0 L %s 0 L %s %s L %s %s L %s %s L %s %s L 0 %s Z" %s %s/>'
            % (
                fmt(width), fmt(width), fmt(height), fmt(x2), fmt(height),
                fmt(tip_x), fmt(tip_y), fmt(x1), fmt(height), fmt(height),
                fill_attr, stroke_attr,
            )
        )
    else:
        body = '<rect x="0" y="0" width="%s" height="%s" %s %s/>' % (
            fmt(width), fmt(height), fill_attr, stroke_attr
        )
    flip = ""
    if shape.xfrm.flip_h:
        flip += "scaleX(-1)"
    if shape.xfrm.flip_v:
        flip += " scaleY(-1)"
    flip_attr = (
        ' style="transform:%s;transform-origin:center center"' % flip.strip()
        if flip
        else ""
    )
    return '<svg viewBox="0 0 %s %s" width="100%%" height="100%%" preserveAspectRatio="none"%s>%s%s</svg>' % (
        fmt(width), fmt(height), flip_attr, defs, body
    )


def render_line(shape: Shape, width: float, height: float, scale: float) -> str:
    line = shape.line or Line(color=Color(0, 0, 0), width=12700)
    defs, _fill, stroke_attr = svg_paint(None, line, shape.shape_id, scale)
    x1, y1, x2, y2 = 0.0, 0.0, width, height
    if shape.xfrm.flip_h:
        x1, x2 = x2, x1
    if shape.xfrm.flip_v:
        y1, y2 = y2, y1
    return '<svg viewBox="0 0 %s %s" width="100%%" height="100%%" preserveAspectRatio="none">%s<line x1="%s" y1="%s" x2="%s" y2="%s" %s/></svg>' % (
        fmt(width), fmt(height), defs, fmt(x1), fmt(y1), fmt(x2), fmt(y2), stroke_attr
    )


def render_picture(shape: Shape, width: float, height: float, scale: float) -> str:
    if shape.image is None or shape.mime is None:
        return (
            '<div class="fallback" style="position:absolute;inset:0;border:1px dashed #b0b0b0;'
            'background:rgba(128,128,128,.05);"></div>'
        )
    data = "data:%s;base64,%s" % (shape.mime, base64.b64encode(shape.image).decode("ascii"))
    l, t, r, b = shape.image_crop
    l = max(0.0, min(0.95, l))
    t = max(0.0, min(0.95, t))
    r = max(0.0, min(0.95, r))
    b = max(0.0, min(0.95, b))
    flip = ""
    if shape.xfrm.flip_h:
        flip += "scaleX(-1)"
    if shape.xfrm.flip_v:
        flip += " scaleY(-1)"
    flip_style = (
        "transform:%s;transform-origin:center center;" % flip.strip() if flip else ""
    )
    if l == 0 and t == 0 and r == 0 and b == 0:
        return '<img src="%s" alt="" style="position:absolute;inset:0;width:100%%;height:100%%;object-fit:fill;%s"/>' % (
            data,
            flip_style,
        )
    gid = "clip" + re.sub(r"[^A-Za-z0-9_-]", "", shape.shape_id or "p")
    crop_w = max(0.01, 1.0 - l - r)
    crop_h = max(0.01, 1.0 - t - b)
    x = -l / crop_w * width
    y = -t / crop_h * height
    w = width / crop_w
    h = height / crop_h
    flip_attr = ' style="%s"' % flip_style if flip_style else ""
    return (
        '<svg viewBox="0 0 %s %s" width="100%%" height="100%%" preserveAspectRatio="none"%s>'
        '<defs><clipPath id="%s"><rect x="0" y="0" width="%s" height="%s"/></clipPath></defs>'
        '<g clip-path="url(#%s)"><image href="%s" x="%s" y="%s" width="%s" height="%s" preserveAspectRatio="none"/></g>'
        "</svg>"
        % (fmt(width), fmt(height), flip_attr, gid, fmt(width), fmt(height), gid, data, fmt(x), fmt(y), fmt(w), fmt(h))
    )


def render_table(shape: Shape) -> str:
    table = shape.table
    if table is None:
        return ""
    total = sum(table.cols) or 1
    colgroup = "".join(
        '<col style="width:%.4f%%"/>' % (100.0 * col / total) for col in table.cols
    )
    rows_html: list[str] = []
    for row in table.rows:
        cells_html: list[str] = []
        for cell in row:
            style = ["padding:2px 4px", "vertical-align:%s" % ("middle" if cell.anchor == "ctr" else "top")]
            if cell.fill is not None and cell.fill.kind == "solid" and cell.fill.color is not None:
                style.append("background:%s" % cell.fill.color.css())
            attrs = ""
            if cell.grid_span > 1:
                attrs += ' colspan="%d"' % cell.grid_span
            if cell.row_span > 1:
                attrs += ' rowspan="%d"' % cell.row_span
            cells_html.append(
                '<td%s style="%s">%s</td>'
                % (
                    attrs,
                    ";".join(style),
                    "<br/>".join(html_mod.escape(line) for line in cell.text.splitlines()) or "&nbsp;",
                )
            )
        rows_html.append("<tr>%s</tr>" % "".join(cells_html))
    return (
        '<table style="position:absolute;inset:0;width:100%%;height:100%%;border-collapse:collapse;'
        "table-layout:fixed;font:12px sans-serif;color:#222;background:#fff;border:1px solid #d0d0d0;\">"
        "<colgroup>%s</colgroup><tbody>%s</tbody></table>"
        % (colgroup, "".join(rows_html))
    )


def render_text(shape: Shape, scale: float) -> str:
    body = shape.text
    if body is None:
        return ""
    padding = [
        body.t_ins * scale,
        body.r_ins * scale,
        body.b_ins * scale,
        body.l_ins * scale,
    ]
    justify = {"t": "flex-start", "ctr": "center", "b": "flex-end"}.get(body.anchor, "flex-start")
    wrap_css = "white-space:nowrap" if body.wrap == "none" else "white-space:pre-wrap"
    shift = 0.0
    if body.anchor == "ctr":
        shift = CENTER_TEXT_SHIFT_PX_AT_1320 * (scale / (1320.0 / 12192000.0))
    style = [
        "position:absolute",
        "inset:0",
        "display:flex",
        "flex-direction:column",
        "justify-content:%s" % justify,
        "align-items:stretch",
        "overflow:visible",
        "padding:%spx %spx %spx %spx" % tuple(fmt(v) for v in padding),
        "box-sizing:border-box",
        wrap_css,
    ]
    if shift:
        style.append("transform:translateY(%spx)" % fmt(shift))

    parts: list[str] = []
    for para in body.paras:
        base_size = max((run.size for run in para.runs), default=18.0)
        if para.line_pts is not None:
            line_height = para.line_pts * EMU_PER_PT * scale
        elif para.line_pct is not None:
            line_height = base_size * EMU_PER_PT * scale * LINE_HEIGHT * para.line_pct
        else:
            line_height = base_size * EMU_PER_PT * scale * LINE_HEIGHT
        if body.ln_reduce:
            line_height *= max(0.5, 1.0 - body.ln_reduce)
        pstyle = [
            "margin:0",
            "text-align:%s" % para.align,
            "line-height:%spx" % fmt(line_height),
        ]
        if para.before_pts:
            pstyle.append("margin-top:%spx" % fmt(para.before_pts * EMU_PER_PT * scale))
        if para.after_pts:
            pstyle.append("margin-bottom:%spx" % fmt(para.after_pts * EMU_PER_PT * scale))
        if para.mar_l:
            pstyle.append("margin-left:%spx" % fmt(para.mar_l * scale))
            pstyle.append("padding-left:0")
        if para.indent:
            pstyle.append("text-indent:%spx" % fmt(para.indent * scale))

        run_html: list[str] = []
        if para.bullet:
            indent_px = -para.indent * scale if para.indent < 0 else 18.0
            run_html.append(
                '<span class="bullet" style="display:inline-block;width:%spx;text-indent:0">%s</span>'
                % (fmt(indent_px), html_mod.escape(para.bullet))
            )
        for run in para.runs:
            if run.is_break:
                run_html.append("<br/>")
                continue
            rstyle = [
                "font-family:%s" % run.family,
                "font-size:%spx" % fmt(run.size * EMU_PER_PT * scale),
                "color:%s" % run.color.css(),
            ]
            if run.bold:
                rstyle.append("font-weight:700")
            if run.italic:
                rstyle.append("font-style:italic")
            if run.underline:
                rstyle.append("text-decoration:underline")
            if run.baseline:
                rstyle.append("vertical-align:%s" % run.baseline)
                rstyle.append("font-size:0.72em")
            run_html.append(
                '<span style="%s">%s</span>'
                % (html_mod.escape(";".join(rstyle), quote=True), html_mod.escape(run.text))
            )
        if not run_html:
            run_html.append("&nbsp;")
        parts.append(
            '<p style="%s">%s</p>'
            % (html_mod.escape(";".join(pstyle), quote=True), "".join(run_html))
        )

    return '<div class="text" style="%s">%s</div>' % (
        html_mod.escape(";".join(style), quote=True),
        "".join(parts),
    )


def render_slide(slide: Slide, width_px: float, scale: float) -> str:
    bg = slide.background.css() if slide.background is not None else "#fff"
    shape_html = "".join(render_shape(shape, scale) for shape in slide.shapes)
    slide_style = "width:%spx;height:%spx;background:%s" % (
        fmt(width_px),
        fmt(slide.height * scale),
        bg,
    )
    attrs = ['class="slide"', f'data-slide="{slide.index}"', f'aria-label="Slide {slide.index}"']
    if slide.hidden:
        # Additive contract attribute: consumers that do not know it ignore it,
        # and html-to-slides restores the hidden flag from it.
        attrs.append('data-hidden="true"')
    kinds = list(dict.fromkeys(record.kind for record in slide.records))
    if kinds:
        attrs.append(f'data-warnings="{html_mod.escape(" ".join(kinds))}"')
    attrs.append(f'style="{html_mod.escape(slide_style, quote=True)}"')
    return "<section %s>%s</section>" % (" ".join(attrs), shape_html)


HTML_CSS = """
*{box-sizing:border-box}
html,body{margin:0;padding:0}
body{background:var(--stage);color:#111;font-family:"Microsoft YaHei","PingFang SC",Arial,sans-serif}
main.deck{display:flex;flex-direction:column;align-items:center;gap:var(--gap);padding:var(--page-padding) 0}
section.slide{position:relative;flex:none;overflow:visible}
section.slide .shape{position:absolute}
section.slide svg{position:absolute;inset:0;width:100%;height:100%;overflow:visible;display:block}
#canvas-only{position:absolute;width:1px;height:1px;margin:-1px;padding:0;border:0;overflow:hidden;clip:rect(0 0 0 0);clip-path:inset(50%);white-space:nowrap}
label.slide-view{position:fixed;top:2px;right:8px;z-index:9;display:flex;align-items:center;padding:1px 8px 1px 4px;border-radius:10px;background:#ffffffdd;color:#111;font:11px/18px "Microsoft YaHei","PingFang SC",Arial,sans-serif;cursor:pointer;user-select:none;-webkit-user-select:none}
label.slide-view .slide-view-track{position:relative;display:inline-block;width:20px;height:11px;margin-right:5px;border-radius:6px;background:#c8ccd2;transition:background .1s}
label.slide-view .slide-view-track::after{content:"";position:absolute;top:1.5px;left:1.5px;width:8px;height:8px;border-radius:50%;background:#fff;box-shadow:0 0 1px #0004;transition:left .1s}
#canvas-only:checked ~ label.slide-view{background:#e8f0fe;color:#111}
#canvas-only:checked ~ label.slide-view .slide-view-track{background:#0b5cd5}
#canvas-only:checked ~ label.slide-view .slide-view-track::after{left:10.5px}
#canvas-only:focus-visible ~ label.slide-view{outline:2px solid #0b5cd5;outline-offset:2px}
#canvas-only:checked ~ main.deck section.slide{overflow:hidden}
aside.slide-notes{flex:none;padding:12px 18px 14px;border-radius:6px;background:#ffffff;color:#1f2328;font:14px/1.55 "Microsoft YaHei","PingFang SC",Arial,sans-serif;text-align:left;box-shadow:0 1px 4px #0003}
aside.slide-notes .slide-notes-label{margin:0 0 6px;font:600 12px/18px "Microsoft YaHei","PingFang SC",Arial,sans-serif;color:#6b7280;letter-spacing:.08em}
aside.slide-notes p{margin:0}
aside.slide-notes p+p{margin-top:.45em}
#canvas-only:checked ~ main.deck aside.slide-notes{display:none}
@media print{label.slide-view,aside.slide-notes{display:none}}
"""

# The page chrome's view switch: a script-free checkbox whose :checked state
# clips the slide canvas. It sits before <main class="deck"> so the sibling
# combinator can reach the section. Export never reads it (it is outside
# <section class="slide">), and every page carries it byte for byte.
VIEW_SWITCH_HTML = (
    '<input type="checkbox" id="canvas-only"/>\n'
    '<label for="canvas-only" class="slide-view" '
    'title="只显示画布内的内容，隐藏画布外的形状">'
    '<span class="slide-view-track"></span>只看画布内容</label>\n'
)


def page_dir(index: int) -> str:
    return f"slide-{index:03d}"


def render_notes(slide: Slide, width_px: float) -> str:
    """The optional notes block under a page; empty when the deck has no notes."""
    if not slide.notes:
        return ""
    paragraphs = "\n".join(
        "<p>%s</p>"
        % "<br/>".join(html_mod.escape(segment, quote=False) for segment in text.split("\n"))
        for text in slide.notes
    )
    return (
        '<aside class="slide-notes" data-notes style="width:%spx">\n'
        '<div class="slide-notes-label">备注</div>\n'
        "%s\n</aside>"
        % (fmt(width_px), paragraphs)
    )


def page_head(deck: Deck, stage: str, gap: float, page_padding: float) -> str:
    """The document head every page shares, byte for byte."""
    title = html_mod.escape(deck.source_name)
    return (
        "<!doctype html>\n"
        '<html lang="zh-CN" data-contract="%s"><head><meta charset="utf-8"/>'
        '<meta name="viewport" content="width=device-width, initial-scale=1"/>'
        "<title>%s</title>\n<style>:root{--stage:%s;--gap:%spx;--page-padding:%spx}%s</style></head>\n"
        % (CONTRACT_VERSION, title, stage, fmt(gap), fmt(page_padding), HTML_CSS)
    )


def build_page(deck: Deck, slide: Slide, width_px: float, scale: float, head: str) -> str:
    warnings_comment = ""
    if slide.warnings:
        safe = "\n".join(w.replace("--", "- -") for w in slide.warnings)
        warnings_comment = "<!-- slide-contract warnings:\n%s\n-->\n" % safe
    body = render_slide(slide, width_px, scale)
    notes = render_notes(slide, width_px)
    inner = body if notes == "" else body + "\n" + notes
    return '%s<body>\n%s%s<main class="deck">\n%s\n</main></body></html>\n' % (
        head,
        warnings_comment,
        VIEW_SWITCH_HTML,
        inner,
    )


# ---------------------------------------------------------------------------
# Deck conversion
# ---------------------------------------------------------------------------


def load_deck(path: Path, skip_hidden: bool, debug: bool) -> Deck:
    if path.suffix.lower() == ".ppt":
        raise ConversionError(
            "legacy .ppt is not a ZIP/XML format. Convert it to .pptx first: "
            "load the office skill and use office_convert, or use PowerPoint Save As."
        )
    pkg = Package(path)
    try:
        pres_path = "ppt/presentation.xml"
        if not pkg.has(pres_path):
            raise ConversionError("not a PowerPoint package: ppt/presentation.xml is missing")
        pres_root = pkg.xml(pres_path)
        sld_sz = pres_root.find(qn("p", "sldSz"))
        if sld_sz is None:
            raise ConversionError("presentation.xml has no slide size")
        slide_w = int_attr(sld_sz, "cx", 12192000)
        slide_h = int_attr(sld_sz, "cy", 6858000)
        pres_rels = pkg.rels(pres_path)
        slide_paths: list[str] = []
        sld_list = pres_root.find(qn("p", "sldIdLst"))
        if sld_list is not None:
            for sld_id in sld_list.findall(qn("p", "sldId")):
                rid = sld_id.get(qn("r", "id"))
                if rid and rid in pres_rels:
                    slide_paths.append(pres_rels[rid][1])
        if not slide_paths:
            slide_paths = sorted(
                name for name in pkg.names
                if re.match(r"ppt/slides/slide\d+\.xml$", name)
            )
        slides: list[Slide] = []
        for index, slide_path in enumerate(slide_paths, start=1):
            root = pkg.xml(slide_path)
            hidden = root.get("show") == "0"
            if skip_hidden and hidden:
                continue
            slide = build_slide(pkg, slide_path, index, index, (slide_w, slide_h))
            slide.hidden = hidden
            slides.append(slide)
        warnings = [w for slide in slides for w in slide.warnings]
        records = [record for slide in slides for record in slide.records]
        return Deck(
            slides=slides,
            width=slide_w,
            height=slide_h,
            source_name=path.stem,
            warnings=warnings,
            records=records,
        )
    finally:
        pkg.close()


def write_report(deck: Deck, path: Path, width_px: float, source: Path) -> None:
    """Write the machine-readable per-slide conversion report."""
    payload = {
        "contract": CONTRACT_VERSION,
        "generator": "slides-to-html %s" % VERSION,
        "source": source.name,
        "slide_count": len(deck.slides),
        "width_px": width_px,
        "height_px": round(deck.height * width_px / deck.width, 3) if deck.width else None,
        "slides": [
            {
                "index": slide.index,
                "file": f"slides/{page_dir(slide.index)}/slide.html",
                "hidden": slide.hidden,
                "grade": slide.grade,
                "warnings": [
                    {"kind": record.kind, "detail": record.detail, "shape": record.shape}
                    for record in slide.records
                ],
                "unsupported": slide.unsupported_names,
            }
            for slide in deck.slides
        ],
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = path.with_name(path.name + ".tmp")
    tmp_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(tmp_path, path)


def desk_dir_name(source: Path) -> str:
    """The default desk directory for a deck: `<stem>.desk`.

    The stem is the input file name without `.pptx`, made safe for a directory
    name. The Slides Desk plugin derives the same name with the same rules.
    """
    stem = source.stem or source.name
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", stem)
    safe = re.sub(r"\s+", "-", safe).strip("-._") or "deck"
    return "%s.desk" % safe


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def install_source(source: Path, target: Path, force: bool) -> Path:
    """Keep the uploaded deck in the desk as `source.pptx`, exactly once."""
    destination = target / SOURCE_NAME
    if destination.exists():
        if destination.resolve() != source.resolve():
            if not force and _sha256(destination) != _sha256(source):
                raise ConversionError(
                    "%s exists with different content (use --force to replace it)"
                    % destination
                )
    tmp_path = destination.with_name(destination.name + ".tmp")
    shutil.copyfile(source, tmp_path)
    os.replace(tmp_path, destination)
    return destination


def convert(
    input_path: Path,
    output_path: Path,
    width: float = 1280.0,
    stage: str = "#1f2428",
    gap: float = 48.0,
    page_padding: float = 24.0,
    skip_hidden: bool = False,
    force: bool = False,
    quiet: bool = False,
    debug: bool = False,
    report_path: Optional[Path] = None,
) -> tuple[Path, Deck]:
    if input_path.suffix.lower() == ".ppt":
        raise ConversionError(
            "legacy .ppt is not a ZIP/XML format. Convert it to .pptx first: "
            "load the office skill and use office_convert, or use PowerPoint Save As."
        )
    if input_path.suffix.lower() != ".pptx":
        raise ConversionError("input must be a .pptx file")
    if not input_path.exists():
        raise ConversionError(f"input not found: {input_path}")
    if width <= 0:
        raise ConversionError("--width must be positive")

    deck = load_deck(input_path, skip_hidden, debug)
    if not deck.slides:
        raise ConversionError("no slides to convert")
    scale = width / float(deck.width)

    target = Path(output_path)
    if target.exists() and not target.is_dir():
        raise ConversionError(f"output must be a directory, not a file: {target}")
    if target.suffix.lower() in (".html", ".htm"):
        raise ConversionError(
            f"output is a directory, not an HTML file: {target} (pass -o <dir>)"
        )
    if target.is_dir() and any(target.iterdir()) and not force:
        raise ConversionError(
            f"output directory is not empty (use --force to replace): {target}"
        )

    target.mkdir(parents=True, exist_ok=True)
    source_copy = install_source(input_path, target, force)

    slides_root = target / "slides"
    if slides_root.exists():
        if not force:
            raise ConversionError(f"{slides_root} exists (use --force to replace it)")
        shutil.rmtree(slides_root)
    slides_root.mkdir(parents=True)
    head = page_head(deck, stage, gap, page_padding)
    for slide in deck.slides:
        directory = slides_root / page_dir(slide.index)
        directory.mkdir()
        page_file = directory / "slide.html"
        tmp_path = directory / "slide.html.tmp"
        tmp_path.write_text(build_page(deck, slide, width, scale, head), encoding="utf-8")
        os.replace(tmp_path, page_file)
    if report_path is not None:
        write_report(deck, report_path, width, input_path)

    if not quiet:
        shape_count = sum(len(slide.shapes) for slide in deck.slides)
        print(f"slides: {len(deck.slides)}")
        print(f"shapes: {shape_count}")
        print(f"warnings: {len(deck.warnings)}")
        print(f"output: {target}")
        print(f"source: {source_copy}")
        if report_path is not None:
            print(f"report: {report_path}")
    if deck.warnings:
        for warning in deck.warnings:
            print(f"warning: {warning}", file=sys.stderr)
    if debug:
        for slide in deck.slides:
            names = ", ".join(f"{shape.name or shape.shape_id}({shape.geom})" for shape in slide.shapes)
            print(f"debug: slide {slide.index}: {names}", file=sys.stderr)
    return output_path, deck


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Convert a .pptx deck into a desk directory of self-contained per-slide HTML documents.",
        epilog="The desk is <stem>.desk (the input file name without .pptx): it holds the uploaded deck as source.pptx and one page per slide at slides/slide-NNN/slide.html - a fixed canvas on a dark stage, off-canvas shapes visible, all text selectable. Nothing else is written into it.",
    )
    parser.add_argument("input", type=Path, help="input .pptx file")
    parser.add_argument("-o", "--output", type=Path, help="desk directory to fill (default: ./<input name without .pptx>.desk)")
    parser.add_argument("--width", type=float, default=1280.0, help="CSS width of each slide canvas in px (default: 1280)")
    parser.add_argument("--background", default="#1f2428", help="CSS background of the stage (default: #1f2428)")
    parser.add_argument("--gap", type=float, default=48.0, help="CSS --gap kept in the page chrome (default: 48)")
    parser.add_argument("--page-padding", type=float, default=24.0, help="vertical page padding in px (default: 24)")
    parser.add_argument("--skip-hidden", action="store_true", help="skip slides marked hidden in PowerPoint")
    parser.add_argument(
        "--report",
        type=Path,
        metavar="JSON",
        nargs="?",
        const=TEMP_REPORT,
        help="write a per-slide conversion report (contract version, grades, warnings); "
        "give no path to write it under the system temp directory, outside the desk",
    )
    parser.add_argument("--count", action="store_true", help="print the number of source slides and exit")
    parser.add_argument("--force", action="store_true", help="replace an existing slide tree and source.pptx")
    parser.add_argument("--quiet", action="store_true", help="suppress the summary")
    parser.add_argument("--debug", action="store_true", help="print extra diagnostics")
    parser.add_argument("--version", action="version", version="slides-to-html %s" % VERSION)
    return parser


def main(argv: Optional[list[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.count:
        try:
            deck = load_deck(args.input, args.skip_hidden, args.debug)
        except ConversionError as exc:
            print(f"error: {exc}", file=sys.stderr)
            return 1
        print(len(deck.slides))
        return 0
    output = args.output or (Path.cwd() / desk_dir_name(args.input))
    report = args.report
    if report is TEMP_REPORT:
        report = Path(tempfile.gettempdir()) / "slides-to-html" / output.name / "report.json"
    try:
        convert(
            input_path=args.input,
            output_path=output,
            width=args.width,
            stage=args.background,
            gap=args.gap,
            page_padding=args.page_padding,
            skip_hidden=args.skip_hidden,
            force=args.force,
            quiet=args.quiet,
            debug=args.debug,
            report_path=report,
        )
    except ConversionError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
