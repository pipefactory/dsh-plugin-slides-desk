#!/usr/bin/env python3
"""Convert ppt-like HTML into an editable PowerPoint deck.

The input is a deck **directory**: ``<dir>/slides/slide-NNN/slide.html``, one
complete document per page. The markup contract (version 1) is:

* one ``<section class="slide">`` per page document, with an absolute px size
  and a CSS background;
* one direct ``<div class="shape">`` per shape, positioned with
  ``left/top/width/height`` px, carrying ``data-shape-name`` and a
  ``data-shape-type`` hint;
* geometry as inline SVG (rect, roundRect, ellipse, line, path, polygon) or
  an ``<img>`` data URI; text as a ``.text`` div with ``<p>`` / ``<span>``;
* basic ``<table>`` shapes;
* ``data-contract`` on ``<html>`` naming the contract version.

The contract is self-contained: see ``docs/html-contract.md``. Nothing here
depends on which tool produced the HTML.
"""

from __future__ import annotations

import argparse
import base64
import copy
import json
import math
import os
import re
import shutil
import sys
import urllib.parse
from dataclasses import dataclass, field, replace
from html.parser import HTMLParser
from io import BytesIO
from pathlib import Path
from typing import Optional

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

SLIDE_WIDTH_EMU = 12192000  # 13.333 in, the standard 16:9 deck width
EMU_PER_PT = 12700
DEFAULT_CANVAS_WIDTH = 1280.0
DEFAULT_FONT_PX = 16.0
DEFAULT_LINE_HEIGHT = 1.21

# Version of the ppt-like HTML contract this converter implements.
CONTRACT_VERSION = "1"

# A deck is a directory of single-page documents; only this file is read.
PAGE_FILE = "slide.html"
PAGE_DIR_RE = re.compile(r"^slide-(\d{3})$")
STYLE_RE = re.compile(r"<style\b[^>]*>(.*?)</style>", re.S | re.I)


class ConversionError(RuntimeError):
    """A fatal input or output problem."""


# --------------------------------------------------------------------------
# Small CSS / DOM helpers
# --------------------------------------------------------------------------


def parse_style(text: Optional[str]) -> dict[str, str]:
    style: dict[str, str] = {}
    for item in (text or "").split(";"):
        if ":" not in item:
            continue
        key, value = item.split(":", 1)
        key = key.strip().lower()
        if key:
            style[key] = value.strip()
    return style


_LENGTH_RE = re.compile(
    r"^(-?(?:\d+(?:\.\d*)?|\.\d+))(px|pt|em|rem|%)?$", re.IGNORECASE
)


def css_px(value: Optional[str], base: Optional[float] = None) -> Optional[float]:
    """Return a CSS length in CSS px, or None when it cannot be interpreted."""
    if value is None:
        return None
    text = value.strip()
    if not text or text.lower() in ("auto", "none", "normal", "initial", "inherit"):
        return None
    match = _LENGTH_RE.match(text)
    if not match:
        return None
    number = float(match.group(1))
    unit = (match.group(2) or "").lower()
    if unit in ("", "px"):
        return number
    if unit == "pt":
        return number * 96.0 / 72.0
    if unit in ("em", "rem") and base is not None:
        return number * base
    return None


def expand_four(value: str) -> list[float]:
    parts = value.split()
    nums = [css_px(part) for part in parts]
    if not nums or any(n is None for n in nums):
        return [0.0, 0.0, 0.0, 0.0]
    vals = [float(n) for n in nums]
    if len(vals) == 1:
        return vals * 4
    if len(vals) == 2:
        return [vals[0], vals[1], vals[0], vals[1]]
    if len(vals) == 3:
        return [vals[0], vals[1], vals[2], vals[1]]
    return vals[:4]


def padding_values(style: dict[str, str]) -> list[float]:
    """Top, right, bottom, left in CSS px."""
    values = expand_four(style["padding"]) if "padding" in style else [0.0] * 4
    for key, index in (
        ("padding-top", 0),
        ("padding-right", 1),
        ("padding-bottom", 2),
        ("padding-left", 3),
    ):
        if key in style:
            length = css_px(style[key])
            if length is not None:
                values[index] = length
    return values


_NAMED_COLORS = {
    "black": (0, 0, 0),
    "white": (255, 255, 255),
    "red": (255, 0, 0),
    "green": (0, 128, 0),
    "blue": (0, 0, 255),
    "yellow": (255, 255, 0),
    "gray": (128, 128, 128),
    "grey": (128, 128, 128),
    "silver": (192, 192, 192),
    "maroon": (128, 0, 0),
    "navy": (0, 0, 128),
    "teal": (0, 128, 128),
    "orange": (255, 165, 0),
    "purple": (128, 0, 128),
    "lime": (0, 255, 0),
    "aqua": (0, 255, 255),
    "fuchsia": (255, 0, 255),
}


@dataclass(frozen=True)
class Rgb:
    r: int
    g: int
    b: int
    a: float = 1.0

    def rgb_color(self) -> RGBColor:
        return RGBColor(self.r, self.g, self.b)


def parse_color(value: Optional[str]) -> Optional[Rgb]:
    if value is None:
        return None
    text = value.strip()
    lowered = text.lower()
    if lowered in ("none", "transparent", "currentcolor", "initial", "inherit"):
        return None
    if lowered.startswith("#"):
        digits = lowered[1:]
        if len(digits) == 3:
            digits = "".join(ch * 2 for ch in digits)
        if len(digits) == 6:
            return Rgb(int(digits[0:2], 16), int(digits[2:4], 16), int(digits[4:6], 16))
        if len(digits) == 8:
            return Rgb(
                int(digits[0:2], 16),
                int(digits[2:4], 16),
                int(digits[4:6], 16),
                int(digits[6:8], 16) / 255.0,
            )
        return None
    match = re.match(r"rgba?\(([^)]+)\)$", lowered)
    if match:
        parts = [p for p in re.split(r"[,\s/]+", match.group(1)) if p]
        if len(parts) >= 3:
            try:
                r, g, b = (int(round(float(p))) for p in parts[:3])
                a = float(parts[3]) if len(parts) > 3 else 1.0
                return Rgb(max(0, min(255, r)), max(0, min(255, g)), max(0, min(255, b)), a)
            except ValueError:
                return None
    named = _NAMED_COLORS.get(lowered)
    if named:
        return Rgb(*named)
    return None


_CJK_RE = re.compile(r"[\u3400-\u9fff\uf900-\ufaff]")

# Common Latin/Chinese aliases for the same installed font family.  Decks
# authored in Chinese store the Chinese name; CSS usually names the Latin one
# first and lists the Chinese alias as a fallback.
_FONT_ALIASES = {
    "dengxian": "等线",
    "microsoft yahei": "微软雅黑",
    "simsun": "宋体",
    "simhei": "黑体",
    "kaiti": "楷体",
    "fangsong": "仿宋",
    "nsimsun": "新宋体",
    "microsoft jhenghei": "微軟正黑體",
}


def _split_top_level(value: str, separator: str = ",") -> list[str]:
    parts: list[str] = []
    buffer: list[str] = []
    depth = 0
    for character in value:
        if character == "(":
            depth += 1
        elif character == ")":
            depth = max(0, depth - 1)
        if character == separator and depth == 0:
            parts.append("".join(buffer).strip())
            buffer = []
        else:
            buffer.append(character)
    parts.append("".join(buffer).strip())
    return [part for part in parts if part]


def parse_css_gradient(value: Optional[str]) -> Optional[tuple[list[tuple[float, Rgb]], float]]:
    """Parse a two-or-more-stop CSS linear-gradient into stops and an angle."""
    if not value:
        return None
    match = re.match(r"linear-gradient\((.*)\)\s*$", value.strip(), re.IGNORECASE | re.DOTALL)
    if not match:
        return None
    parts = _split_top_level(match.group(1))
    if len(parts) < 2:
        return None

    angle = 180.0
    first = parts[0].strip().lower()
    directions = {
        "to top": 0.0,
        "to right": 90.0,
        "to bottom": 180.0,
        "to left": 270.0,
        "to top right": 45.0,
        "to right top": 45.0,
        "to bottom right": 135.0,
        "to right bottom": 135.0,
        "to bottom left": 225.0,
        "to left bottom": 225.0,
        "to top left": 315.0,
        "to left top": 315.0,
    }
    if first in directions:
        angle = directions[first]
        parts = parts[1:]
    else:
        angle_match = re.match(r"^(-?(?:\d+(?:\.\d*)?|\.\d+))deg$", first)
        if angle_match:
            angle = float(angle_match.group(1))
            parts = parts[1:]

    stops: list[tuple[Optional[float], Rgb]] = []
    for part in parts:
        position: Optional[float] = None
        position_match = re.search(r"\s(-?\d+(?:\.\d*)?)(%?)$", part)
        color_text = part
        if position_match:
            value = float(position_match.group(1))
            position = value / 100.0 if position_match.group(2) == "%" else value
            position = max(0.0, min(1.0, position))
            color_text = part[: position_match.start()].strip()
        color = parse_color(color_text)
        if color is None:
            continue
        stops.append((position, color))
    if len(stops) < 2:
        return None

    if stops[0][0] is None:
        stops[0] = (0.0, stops[0][1])
    if stops[-1][0] is None:
        stops[-1] = (1.0, stops[-1][1])
    for index in range(1, len(stops) - 1):
        if stops[index][0] is None:
            previous = index - 1
            following = index + 1
            while stops[following][0] is None:
                following += 1
            span = following - previous
            stops[index] = (
                stops[previous][0] + (stops[following][0] - stops[previous][0]) * (index - previous) / span,
                stops[index][1],
            )

    resolved = [(float(position), color) for position, color in stops if position is not None]
    drawing_angle = (angle - 90.0) % 360.0
    return resolved, drawing_angle


def _split_font_families(value: str) -> list[str]:
    items: list[str] = []
    buffer: list[str] = []
    quote: Optional[str] = None
    for character in value:
        if quote is not None:
            if character == quote:
                quote = None
            else:
                buffer.append(character)
        elif character in ("\"", "'"):
            quote = character
        elif character == ",":
            items.append("".join(buffer).strip())
            buffer = []
        else:
            buffer.append(character)
    items.append("".join(buffer).strip())
    return [item for item in items if item]


def font_families(value: Optional[str]) -> tuple[Optional[str], Optional[str]]:
    """Return (latin, east-asian) family names from a CSS font-family list.

    The contract emits one stack for both scripts: East Asian faces first,
    a generic separator such as ``serif``, then the Latin faces.  Splitting on
    that separator keeps Latin text in its Latin face while CJK text keeps the
    East Asian face.  Chinese decks also name one font twice, once in English
    and once in Chinese (``"DengXian", "等线"``); the localized alias is used
    when present because it is what PowerPoint stores and renderers resolve.
    """
    if not value:
        return None, None
    raw = _split_font_families(value)
    generics = {"sans-serif", "serif", "monospace", "cursive", "fantasy", "system-ui"}

    separator = next((index for index, name in enumerate(raw) if name.lower() in generics), None)
    before = [
        name for name in (raw if separator is None else raw[:separator]) if name.lower() not in generics
    ]
    after = [] if separator is None else [
        name for name in raw[separator + 1:] if name.lower() not in generics
    ]

    if after:
        latin = after[0]
        east_asian = next((name for name in before if _CJK_RE.search(name)), before[0] if before else latin)
        return latin, east_asian

    families = before
    if not families:
        return None, None
    latin = families[0]
    alias = _FONT_ALIASES.get(latin.lower())
    if alias and any(name == alias for name in families):
        return alias, alias
    east_asian = next((name for name in families if _CJK_RE.search(name)), latin)
    return latin, east_asian


class Node:
    __slots__ = ("tag", "attrs", "parts", "parent")

    def __init__(self, tag: str, attrs: Optional[dict[str, str]] = None, parent: Optional["Node"] = None):
        self.tag = tag
        self.attrs = dict(attrs or {})
        self.parts: list[object] = []
        self.parent = parent

    @property
    def children(self) -> list["Node"]:
        return [part for part in self.parts if isinstance(part, Node)]

    def classes(self) -> list[str]:
        return self.attrs.get("class", "").split()

    def text_content(self) -> str:
        chunks: list[str] = []
        for part in self.parts:
            chunks.append(part if isinstance(part, str) else part.text_content())
        return "".join(chunks)

    def find_all(self, tag: Optional[str] = None, cls: Optional[str] = None) -> list["Node"]:
        found: list[Node] = []
        for child in self.children:
            if (tag is None or child.tag == tag) and (cls is None or cls in child.classes()):
                found.append(child)
            found.extend(child.find_all(tag, cls))
        return found

    def first(self, tag: Optional[str] = None, cls: Optional[str] = None) -> Optional["Node"]:
        for child in self.children:
            if (tag is None or child.tag == tag) and (cls is None or cls in child.classes()):
                return child
            nested = child.first(tag, cls)
            if nested is not None:
                return nested
        return None


_VOID_TAGS = {
    "area", "base", "br", "col", "embed", "hr", "img", "input", "link",
    "meta", "param", "source", "track", "wbr",
    "rect", "ellipse", "line", "path", "polygon", "polyline", "circle",
    "stop", "image", "use",
}


class DomParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.root = Node("#document")
        self.stack: list[Node] = [self.root]

    def handle_starttag(self, tag: str, attrs) -> None:
        node = Node(tag.lower(), {k.lower(): v for k, v in attrs}, self.stack[-1])
        self.stack[-1].parts.append(node)
        if node.tag not in _VOID_TAGS:
            self.stack.append(node)

    def handle_startendtag(self, tag: str, attrs) -> None:
        node = Node(tag.lower(), {k.lower(): v for k, v in attrs}, self.stack[-1])
        self.stack[-1].parts.append(node)

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        for index in range(len(self.stack) - 1, 0, -1):
            if self.stack[index].tag == tag:
                del self.stack[index:]
                return

    def handle_data(self, data: str) -> None:
        if data:
            self.stack[-1].parts.append(data)


def page_notes(root: Node) -> list[str]:
    """The page's optional notes block as plain paragraphs; the first aside wins."""
    asides = root.find_all("aside", "slide-notes")
    if not asides:
        return []
    paragraphs = [text_with_line_breaks(paragraph) for paragraph in asides[0].find_all("p")]
    if not any(text.strip() for text in paragraphs):
        return []
    return paragraphs


def text_with_line_breaks(node: Node) -> str:
    """Flatten a subtree to text, keeping each <br> as a soft line break."""
    chunks: list[str] = []

    def walk(current: Node) -> None:
        for part in current.parts:
            if isinstance(part, str):
                chunks.append(part)
            elif part.tag == "br":
                chunks.append("\n")
            else:
                walk(part)

    walk(node)
    return "".join(chunks)


def parse_dom(text: str) -> Node:
    parser = DomParser()
    parser.feed(text)
    parser.close()
    return parser.root


# --------------------------------------------------------------------------
# Reports
# --------------------------------------------------------------------------


class Report:
    def __init__(self) -> None:
        self.warnings: list[tuple[str, str, Optional[str]]] = []
        self._seen: set[tuple[str, str, Optional[str]]] = set()

    def warn(self, kind: str, message: str, shape: Optional[str] = None) -> None:
        item = (kind, message, shape)
        if item in self._seen:
            return
        self._seen.add(item)
        self.warnings.append(item)

    def emit(self) -> None:
        for kind, message, shape in self.warnings:
            suffix = f" [{shape}]" if shape else ""
            print(f"warning [{kind}] {message}{suffix}", file=sys.stderr)


# --------------------------------------------------------------------------
# SVG paint and geometry
# --------------------------------------------------------------------------


@dataclass
class Paint:
    fill: Optional[Rgb] = None
    gradient: Optional[list[tuple[float, Rgb]]] = None
    gradient_angle: float = 0.0
    stroke: Optional[Rgb] = None
    stroke_width: float = 1.0
    dash: Optional[str] = None


def inherited_attr(node: Node, name: str) -> Optional[str]:
    current: Optional[Node] = node
    while current is not None and current.tag not in ("svg", "#document"):
        if name in current.attrs:
            return current.attrs[name]
        current = current.parent
    return None


def ancestor_svg(node: Node) -> Optional[Node]:
    current = node.parent
    while current is not None:
        if current.tag == "svg":
            return current
        current = current.parent
    return None


def _fraction(value: Optional[str], default: float = 0.0) -> float:
    if value is None:
        return default
    text = value.strip()
    if text.endswith("%"):
        try:
            return float(text[:-1]) / 100.0
        except ValueError:
            return default
    try:
        return float(text)
    except ValueError:
        return default


def find_gradient(svg: Node, gradient_id: str) -> Optional[tuple[list[tuple[float, Rgb]], float]]:
    target = None
    for element in svg.find_all():
        if element.tag.lower() in ("lineargradient", "radialgradient") and element.attrs.get("id") == gradient_id:
            target = element
            break
    if target is None:
        return None
    stops: list[tuple[float, Rgb]] = []
    for child in target.children:
        if child.tag.lower() != "stop":
            continue
        style = parse_style(child.attrs.get("style", ""))
        offset = _fraction(child.attrs.get("offset") or style.get("offset"), 0.0)
        color = parse_color(child.attrs.get("stop-color") or style.get("stop-color") or "#000000")
        opacity = _fraction(child.attrs.get("stop-opacity") or style.get("stop-opacity"), 1.0)
        if color is None:
            continue
        stops.append((max(0.0, min(1.0, offset)), replace(color, a=color.a * opacity)))
    if not stops:
        return None
    stops.sort(key=lambda item: item[0])
    x1 = _fraction(target.attrs.get("x1"), 0.0)
    y1 = _fraction(target.attrs.get("y1"), 0.0)
    x2 = _fraction(target.attrs.get("x2"), 1.0)
    y2 = _fraction(target.attrs.get("y2"), 0.0)
    angle = math.degrees(math.atan2(y2 - y1, x2 - x1)) % 360.0
    if target.tag.lower() == "radialgradient":
        angle = 90.0
    return stops, angle


def parse_paint(node: Node, report: Report, shape_name: str) -> Paint:
    paint = Paint()
    svg = ancestor_svg(node)
    fill_attr = inherited_attr(node, "fill")
    stroke_attr = inherited_attr(node, "stroke")

    if fill_attr and fill_attr.strip().lower().startswith("url("):
        match = re.match(r"url\(\s*#([^)\s]+)\s*\)", fill_attr)
        gradient = find_gradient(svg, match.group(1)) if (svg is not None and match) else None
        if gradient is None:
            report.warn("missing-gradient", "gradient definition not found; fill skipped", shape_name)
        else:
            stops, angle = gradient
            if len(stops) > 2:
                report.warn(
                    "gradient-stops",
                    f"{len(stops)} gradient stops reduced to the first and last",
                    shape_name,
                )
            paint.gradient = stops
            paint.gradient_angle = angle
    elif fill_attr is not None:
        paint.fill = parse_color(fill_attr)
    elif node.tag not in ("line", "polyline"):
        paint.fill = Rgb(0, 0, 0)

    if stroke_attr is not None:
        paint.stroke = parse_color(stroke_attr)
    if paint.stroke is not None:
        width = inherited_attr(node, "stroke-width")
        length = css_px(width) if width else None
        if length is not None:
            paint.stroke_width = length
        paint.dash = inherited_attr(node, "stroke-dasharray")

    fill_opacity = inherited_attr(node, "fill-opacity")
    if fill_opacity is not None:
        alpha = _fraction(fill_opacity, 1.0)
        if paint.fill is not None:
            paint.fill = replace(paint.fill, a=paint.fill.a * alpha)
        if paint.gradient is not None:
            paint.gradient = [(pos, replace(color, a=color.a * alpha)) for pos, color in paint.gradient]

    stroke_opacity = inherited_attr(node, "stroke-opacity")
    if stroke_opacity is not None and paint.stroke is not None:
        alpha = _fraction(stroke_opacity, 1.0)
        paint.stroke = replace(paint.stroke, a=paint.stroke.a * alpha)
    return paint


_PATH_TOKEN_RE = re.compile(
    r"[MmLlHhVvCcSsQqTtAaZz]|-?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?"
)


@dataclass
class PathSegment:
    command: str
    points: list[tuple[float, float]]


def parse_path(data: str) -> list[PathSegment]:
    tokens = _PATH_TOKEN_RE.findall(data or "")
    segments: list[PathSegment] = []
    index = 0
    command: Optional[str] = None
    current = (0.0, 0.0)
    start = (0.0, 0.0)
    previous_control: Optional[tuple[float, float]] = None

    def numbers(count: int) -> list[float]:
        nonlocal index
        values = [float(tokens[index + offset]) for offset in range(count)]
        index += count
        return values

    while index < len(tokens):
        token = tokens[index]
        if token.isalpha():
            command = token
            index += 1
            if command in "Zz":
                segments.append(PathSegment("Z", []))
                current = start
                previous_control = None
                continue
        if command is None:
            raise ConversionError(f"invalid SVG path: {data!r}")

        relative = command.islower()
        upper = command.upper()

        if upper == "M":
            x, y = numbers(2)
            if relative:
                x += current[0]
                y += current[1]
            current = (x, y)
            start = current
            segments.append(PathSegment("M", [current]))
            command = "l" if relative else "L"
        elif upper == "L":
            x, y = numbers(2)
            if relative:
                x += current[0]
                y += current[1]
            current = (x, y)
            segments.append(PathSegment("L", [current]))
            previous_control = None
        elif upper == "H":
            (x,) = numbers(1)
            if relative:
                x += current[0]
            current = (x, current[1])
            segments.append(PathSegment("L", [current]))
            previous_control = None
        elif upper == "V":
            (y,) = numbers(1)
            if relative:
                y += current[1]
            current = (current[0], y)
            segments.append(PathSegment("L", [current]))
            previous_control = None
        elif upper == "C":
            values = numbers(6)
            c1 = (values[0], values[1])
            c2 = (values[2], values[3])
            end = (values[4], values[5])
            if relative:
                c1 = (c1[0] + current[0], c1[1] + current[1])
                c2 = (c2[0] + current[0], c2[1] + current[1])
                end = (end[0] + current[0], end[1] + current[1])
            segments.append(PathSegment("C", [c1, c2, end]))
            current = end
            previous_control = c2
        elif upper == "S":
            values = numbers(4)
            if previous_control is not None:
                c1 = (2 * current[0] - previous_control[0], 2 * current[1] - previous_control[1])
            else:
                c1 = current
            c2 = (values[0], values[1])
            end = (values[2], values[3])
            if relative:
                c2 = (c2[0] + current[0], c2[1] + current[1])
                end = (end[0] + current[0], end[1] + current[1])
            segments.append(PathSegment("C", [c1, c2, end]))
            current = end
            previous_control = c2
        elif upper == "Q":
            values = numbers(4)
            control = (values[0], values[1])
            end = (values[2], values[3])
            if relative:
                control = (control[0] + current[0], control[1] + current[1])
                end = (end[0] + current[0], end[1] + current[1])
            segments.append(PathSegment("Q", [control, end]))
            current = end
            previous_control = control
        elif upper == "T":
            values = numbers(2)
            if previous_control is not None:
                control = (2 * current[0] - previous_control[0], 2 * current[1] - previous_control[1])
            else:
                control = current
            end = (values[0], values[1])
            if relative:
                end = (end[0] + current[0], end[1] + current[1])
            segments.append(PathSegment("Q", [control, end]))
            current = end
            previous_control = control
        elif upper == "A":
            values = numbers(7)
            end = (values[5], values[6])
            if relative:
                end = (end[0] + current[0], end[1] + current[1])
            segments.append(PathSegment("L", [end]))
            current = end
            previous_control = None
        else:
            raise ConversionError(f"unsupported SVG path command {command!r}")
    return segments


def _path_vertices(segments: list[PathSegment]) -> Optional[list[tuple[float, float]]]:
    if not segments or any(segment.command not in ("M", "L", "Z") for segment in segments):
        return None
    vertices = [point for segment in segments for point in segment.points]
    return vertices


def wedge_adjustment(
    segments: list[PathSegment], width: float, height: float
) -> Optional[tuple[float, float]]:
    """Recognise the 7-point wedgeRectCallout path and return (adj1, adj2)."""
    points = _path_vertices(segments)
    if points is None or len(points) != 7 or width <= 0 or height <= 0:
        return None
    p0, p1, p2, p3, tip, p5, p6 = points
    tolerance = 0.5
    if (
        abs(p0[0]) > tolerance
        or abs(p0[1]) > tolerance
        or abs(p1[0] - width) > tolerance
        or abs(p1[1]) > tolerance
        or abs(p2[0] - width) > tolerance
        or abs(p2[1] - height) > tolerance
        or abs(p6[0]) > tolerance
        or abs(p6[1] - height) > tolerance
        or abs(p3[1] - height) > tolerance
        or abs(p5[1] - height) > tolerance
    ):
        return None
    adj1 = tip[0] / width - 0.5
    adj2 = tip[1] / height - 0.5
    return adj1, adj2


def add_custom_geometry(shape, segments: list[PathSegment], width: float, height: float) -> None:
    sp_pr = shape._element.spPr
    preset = sp_pr.find(qn("a:prstGeom"))
    if preset is None:
        return
    scale = 1000.0
    path_w = max(1, int(round(width * scale)))
    path_h = max(1, int(round(height * scale)))
    custom = etree.Element(qn("a:custGeom"))
    etree.SubElement(custom, qn("a:avLst"))
    etree.SubElement(custom, qn("a:gdLst"))
    etree.SubElement(custom, qn("a:ahLst"))
    etree.SubElement(custom, qn("a:cxnLst"))
    path_list = etree.SubElement(custom, qn("a:pathLst"))
    path = etree.SubElement(path_list, qn("a:path"))
    path.set("w", str(path_w))
    path.set("h", str(path_h))

    def point(parent, coords: tuple[float, float]) -> None:
        element = etree.SubElement(parent, qn("a:pt"))
        element.set("x", str(int(round(coords[0] * scale))))
        element.set("y", str(int(round(coords[1] * scale))))

    for segment in segments:
        if segment.command == "M":
            element = etree.SubElement(path, qn("a:moveTo"))
            point(element, segment.points[0])
        elif segment.command == "L":
            element = etree.SubElement(path, qn("a:lnTo"))
            point(element, segment.points[0])
        elif segment.command == "C":
            element = etree.SubElement(path, qn("a:cubicBezTo"))
            for coords in segment.points:
                point(element, coords)
        elif segment.command == "Q":
            element = etree.SubElement(path, qn("a:quadBezTo"))
            for coords in segment.points:
                point(element, coords)
        elif segment.command == "Z":
            etree.SubElement(path, qn("a:close"))
    sp_pr.replace(preset, custom)


def set_wedge_geometry(shape, adj1: float, adj2: float) -> None:
    sp_pr = shape._element.spPr
    preset = sp_pr.find(qn("a:prstGeom"))
    if preset is None:
        return
    preset.set("prst", "wedgeRectCallout")
    av_list = preset.find(qn("a:avLst"))
    if av_list is None:
        av_list = etree.SubElement(preset, qn("a:avLst"))
    for child in list(av_list):
        av_list.remove(child)
    for name, value in (("adj1", adj1), ("adj2", adj2)):
        element = etree.SubElement(av_list, qn("a:gd"))
        element.set("name", name)
        element.set("fmla", f"val {int(round(value * 100000))}")


# --------------------------------------------------------------------------
# Text model
# --------------------------------------------------------------------------


@dataclass
class TextRun:
    text: str = ""
    style: dict[str, str] = field(default_factory=dict)
    tag: str = ""
    is_break: bool = False


@dataclass
class TextPara:
    style: dict[str, str]
    runs: list[TextRun]
    bullet: Optional[str] = None


def parse_text_div(div: Node) -> list[TextPara]:
    paragraphs: list[TextPara] = []
    for paragraph in [child for child in div.children if child.tag == "p"]:
        runs: list[TextRun] = []
        bullet: Optional[str] = None
        for part in paragraph.parts:
            if isinstance(part, str):
                if part:
                    runs.append(TextRun(text=part))
                continue
            if part.tag == "br":
                runs.append(TextRun(is_break=True))
            elif part.tag in ("span", "b", "i", "u", "strong", "em", "a", "code", "small", "sub", "sup"):
                classes = part.classes()
                if "bullet" in classes:
                    bullet = part.text_content()
                    continue
                style = parse_style(part.attrs.get("style", ""))
                if part.tag in ("b", "strong"):
                    style.setdefault("font-weight", "700")
                if part.tag in ("i", "em"):
                    style.setdefault("font-style", "italic")
                if part.tag == "u":
                    style.setdefault("text-decoration", "underline")
                runs.append(TextRun(text=part.text_content(), style=style, tag=part.tag))
            else:
                runs.append(
                    TextRun(text=part.text_content(), style=parse_style(part.attrs.get("style", "")), tag=part.tag)
                )
        paragraphs.append(TextPara(style=parse_style(paragraph.attrs.get("style", "")), runs=runs, bullet=bullet))
    if not paragraphs:
        text = div.text_content().strip()
        if text:
            paragraphs.append(TextPara(style={}, runs=[TextRun(text=text)]))
    return paragraphs


def _run_size_px(run: TextRun, base: float) -> float:
    size = css_px(run.style.get("font-size"), base)
    return size if size is not None and size > 0 else base


def _paragraph_base_size(paragraph: TextPara) -> float:
    sizes = [
        _run_size_px(run, DEFAULT_FONT_PX)
        for run in paragraph.runs
        if not run.is_break and run.text.strip()
    ]
    return max(sizes, default=DEFAULT_FONT_PX)


# --------------------------------------------------------------------------
# Shapes
# --------------------------------------------------------------------------


@dataclass
class ShapeSpec:
    node: Node
    name: str
    left: float
    top: float
    width: float
    height: float
    rotation: float = 0.0



@dataclass
class Ctx:
    emu_per_px: float
    pt_per_px: float
    report: Report
    language: str = "en-US"
    expected_text: list[str] = field(default_factory=list)

    def emu(self, value: float) -> Emu:
        return Emu(int(round(value * self.emu_per_px)))

    def pt(self, value: float) -> Pt:
        return Pt(value * self.pt_per_px)


def read_shape_spec(node: Node, report: Report) -> Optional[ShapeSpec]:
    style = parse_style(node.attrs.get("style", ""))
    left = css_px(style.get("left")) or 0.0
    top = css_px(style.get("top")) or 0.0
    width = css_px(style.get("width"))
    height = css_px(style.get("height"))
    name = node.attrs.get("data-shape-name") or "Shape"
    if width is None or height is None or width <= 0 or height <= 0:
        report.warn("missing-transform", "shape has no usable width/height and was skipped", name)
        return None
    rotation = 0.0
    transform = style.get("transform", "")
    match = re.search(r"rotate\(\s*(-?(?:\d+(?:\.\d*)?|\.\d+))deg\s*\)", transform)
    if match:
        rotation = float(match.group(1))
    return ShapeSpec(node=node, name=name, left=left, top=top, width=width, height=height, rotation=rotation)


def _direct_child(node: Node, tag: str, cls: Optional[str] = None) -> Optional[Node]:
    for child in node.children:
        if child.tag == tag and (cls is None or cls in child.classes()):
            return child
    return None


_PRIMITIVE_TAGS = ("rect", "ellipse", "circle", "line", "path", "polygon", "polyline", "image")


def find_primitive(svg: Node) -> Optional[Node]:
    for child in svg.children:
        if child.tag in _PRIMITIVE_TAGS:
            return child
        if child.tag == "g":
            nested = find_primitive(child)
            if nested is not None:
                return nested
    return None


def set_name(shape, name: str) -> None:
    shape.name = name


def set_transform_extras(shape, spec: ShapeSpec, flip_h: bool = False, flip_v: bool = False) -> None:
    if spec.rotation:
        shape.rotation = spec.rotation % 360.0
    if not (flip_h or flip_v):
        return
    xfrm = shape._element.spPr.find(qn("a:xfrm"))
    if xfrm is None:
        return
    if flip_h:
        xfrm.set("flipH", "1")
    if flip_v:
        xfrm.set("flipV", "1")


def set_alpha(color_format, alpha: float) -> None:
    if alpha >= 0.999:
        return
    try:
        srgb = color_format._color._xClr
    except AttributeError:
        return
    for old in srgb.findall(qn("a:alpha")):
        srgb.remove(old)
    element = etree.SubElement(srgb, qn("a:alpha"))
    element.set("val", str(max(0, min(100000, int(round(alpha * 100000))))))


def apply_fill(fill, paint: Paint, ctx: Ctx, name: str) -> None:
    if paint.gradient:
        stops = paint.gradient
        fill.gradient()
        gradient_stops = fill.gradient_stops
        picked = [stops[0], stops[-1]]
        for index, (position, color) in enumerate(picked):
            if index >= len(gradient_stops):
                break
            gradient_stops[index].color.rgb = color.rgb_color()
            set_alpha(gradient_stops[index].color, color.a)
            gradient_stops[index].position = max(0.0, min(1.0, position))
        try:
            fill.gradient_angle = paint.gradient_angle
        except (ValueError, AttributeError):
            pass
    elif paint.fill is not None:
        fill.solid()
        fill.fore_color.rgb = paint.fill.rgb_color()
        set_alpha(fill.fore_color, paint.fill.a)
    else:
        fill.background()


_DASH_STYLES = {
    "dash": MSO_LINE_DASH_STYLE.DASH,
    "lgdash": MSO_LINE_DASH_STYLE.LONG_DASH,
    "longdash": MSO_LINE_DASH_STYLE.LONG_DASH,
    "dot": MSO_LINE_DASH_STYLE.ROUND_DOT,
    "sysdot": MSO_LINE_DASH_STYLE.SQUARE_DOT,
    "sysdash": MSO_LINE_DASH_STYLE.SQUARE_DOT,
    "dashdot": MSO_LINE_DASH_STYLE.DASH_DOT,
    "lgdashdot": MSO_LINE_DASH_STYLE.LONG_DASH_DOT,
}


def dash_style_from_array(value: Optional[str]) -> Optional[MSO_LINE_DASH_STYLE]:
    if not value:
        return None
    numbers = [float(item) for item in re.findall(r"-?\d+(?:\.\d+)?", value)]
    if not numbers:
        return None
    if len(numbers) >= 4:
        return MSO_LINE_DASH_STYLE.LONG_DASH_DOT if numbers[0] >= 7 else MSO_LINE_DASH_STYLE.DASH_DOT
    first = numbers[0]
    if first <= 1.5:
        return MSO_LINE_DASH_STYLE.ROUND_DOT
    if first <= 3.5:
        return MSO_LINE_DASH_STYLE.SQUARE_DOT
    if first <= 6:
        return MSO_LINE_DASH_STYLE.DASH
    return MSO_LINE_DASH_STYLE.LONG_DASH


def apply_line(line, paint: Paint, ctx: Ctx, name: str) -> None:
    if paint.stroke is None:
        line.fill.background()
        return
    line.color.rgb = paint.stroke.rgb_color()
    set_alpha(line.color, paint.stroke.a)
    line.width = ctx.pt(max(0.25, paint.stroke_width))
    dash = dash_style_from_array(paint.dash)
    if dash is not None:
        line.dash_style = dash


def style_shape(shape, paint: Paint, ctx: Ctx, name: str, fill: bool = True, line: bool = True) -> None:
    try:
        shape.shadow.inherit = False
    except AttributeError:
        pass
    if fill:
        apply_fill(shape.fill, paint, ctx, name)
    if line:
        apply_line(shape.line, paint, ctx, name)


def set_ea_font(run, family: str) -> None:
    r_pr = run._r.get_or_add_rPr()
    ea = r_pr.find(qn("a:ea"))
    if ea is None:
        ea = etree.Element(qn("a:ea"))
        latin = r_pr.find(qn("a:latin"))
        if latin is not None:
            latin.addnext(ea)
        else:
            r_pr.append(ea)
    ea.set("typeface", family)


def apply_text(shape, text_div: Node, ctx: Ctx, name: str) -> None:
    style = parse_style(text_div.attrs.get("style", ""))
    top, right, bottom, left = padding_values(style)
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = style.get("white-space", "") != "nowrap"
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.margin_left = ctx.emu(left)
    frame.margin_right = ctx.emu(right)
    frame.margin_top = ctx.emu(top)
    frame.margin_bottom = ctx.emu(bottom)

    justify = style.get("justify-content", "flex-start")
    frame.vertical_anchor = {
        "center": MSO_ANCHOR.MIDDLE,
        "flex-end": MSO_ANCHOR.BOTTOM,
        "end": MSO_ANCHOR.BOTTOM,
    }.get(justify, MSO_ANCHOR.TOP)

    paragraphs = parse_text_div(text_div)
    for index, paragraph in enumerate(paragraphs):
        target = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        base = _paragraph_base_size(paragraph)

        align = paragraph.style.get("text-align", "left").lower()
        target.alignment = {
            "center": PP_ALIGN.CENTER,
            "right": PP_ALIGN.RIGHT,
            "justify": PP_ALIGN.JUSTIFY,
        }.get(align, PP_ALIGN.LEFT)

        line_height = css_px(paragraph.style.get("line-height"), base)
        if line_height is not None and abs(line_height - base * DEFAULT_LINE_HEIGHT) > 0.15:
            target.line_spacing = ctx.pt(line_height)

        before = css_px(paragraph.style.get("margin-top"))
        if before:
            target.space_before = ctx.pt(before)
        after = css_px(paragraph.style.get("margin-bottom"))
        if after:
            target.space_after = ctx.pt(after)

        indent = css_px(paragraph.style.get("text-indent"))
        margin_left = css_px(paragraph.style.get("margin-left"))
        p_pr = target._p.get_or_add_pPr()
        if margin_left:
            p_pr.set("marL", str(int(round(margin_left * ctx.emu_per_px))))
        if indent:
            p_pr.set("indent", str(int(round(indent * ctx.emu_per_px))))

        if paragraph.bullet:
            bullet_indent = abs(indent) if indent else 18.0
            mar_l = int(round(bullet_indent * ctx.emu_per_px))
            p_pr.set("marL", str(mar_l))
            p_pr.set("indent", str(-mar_l))
            for old in p_pr.findall(qn("a:buNone")):
                p_pr.remove(old)
            bu_font = etree.SubElement(p_pr, qn("a:buFont"))
            bu_font.set("typeface", "Arial")
            bu_char = etree.SubElement(p_pr, qn("a:buChar"))
            bu_char.set("char", paragraph.bullet)

        for run_spec in paragraph.runs:
            if run_spec.is_break:
                target.add_line_break()
                continue
            run = target.add_run()
            run.text = run_spec.text
            if run_spec.text.strip():
                ctx.expected_text.append(run_spec.text)

            size = _run_size_px(run_spec, base)
            font = run.font
            font.size = ctx.pt(size)
            weight = run_spec.style.get("font-weight", "").lower()
            font.bold = weight in ("bold", "bolder") or (weight.isdigit() and int(weight) >= 600)
            font.italic = run_spec.style.get("font-style", "").lower() in ("italic", "oblique")
            font.underline = "underline" in run_spec.style.get("text-decoration", "").lower()

            family, east_asian = font_families(run_spec.style.get("font-family"))
            if family:
                font.name = family
                set_ea_font(run, east_asian or family)

            color = parse_color(run_spec.style.get("color"))
            if color is None:
                color = Rgb(0, 0, 0)
            font.color.rgb = color.rgb_color()
            set_alpha(font.color, color.a)

            vertical = run_spec.style.get("vertical-align", "").lower()
            if vertical in ("super", "sub"):
                run._r.get_or_add_rPr().set("baseline", "30000" if vertical == "super" else "-25000")
            run._r.get_or_add_rPr().set("lang", ctx.language)
            run._r.get_or_add_rPr().set("altLang", "en-US")


def add_textbox(slide, spec: ShapeSpec, ctx: Ctx):
    shape = slide.shapes.add_textbox(
        ctx.emu(spec.left), ctx.emu(spec.top), ctx.emu(spec.width), ctx.emu(spec.height)
    )
    set_name(shape, spec.name)
    set_transform_extras(shape, spec)
    paint = Paint()
    apply_fill(shape.fill, paint, ctx, spec.name)
    apply_line(shape.line, paint, ctx, spec.name)
    return shape


def add_placeholder(slide, spec: ShapeSpec, ctx: Ctx, label: str = "unsupported"):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        ctx.emu(spec.left),
        ctx.emu(spec.top),
        ctx.emu(spec.width),
        ctx.emu(spec.height),
    )
    set_name(shape, spec.name)
    set_transform_extras(shape, spec)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(0xF2, 0xF2, 0xF2)
    shape.line.color.rgb = RGBColor(0x8A, 0x8A, 0x8A)
    shape.line.width = Pt(1)
    shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    try:
        shape.shadow.inherit = False
    except AttributeError:
        pass
    frame = shape.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER
    run = paragraph.add_run()
    run.text = label
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    ctx.expected_text.append(label)
    return shape


# --------------------------------------------------------------------------
# Images
# --------------------------------------------------------------------------


def decode_data_uri(src: Optional[str]) -> Optional[tuple[bytes, str]]:
    if not src or not src.startswith("data:"):
        return None
    match = re.match(r"data:([^;,]*)(;base64)?,(.*)$", src, re.DOTALL)
    if not match:
        return None
    mime = match.group(1) or "application/octet-stream"
    payload = match.group(3)
    try:
        if match.group(2):
            data = base64.b64decode(payload, validate=False)
        else:
            data = urllib.parse.unquote_to_bytes(payload)
    except (ValueError, TypeError):
        return None
    return data, mime


def add_picture(slide, spec: ShapeSpec, image_node: Node, ctx: Ctx):
    src = image_node.attrs.get("src") or image_node.attrs.get("href")
    decoded = decode_data_uri(src)
    if decoded is None:
        label = "external image" if src and not src.startswith("data:") else "missing image"
        ctx.report.warn("missing-image", f"{label} was replaced by a placeholder", spec.name)
        return add_placeholder(slide, spec, ctx, label)
    data, mime = decoded
    if "svg" in mime:
        ctx.report.warn("image-format", "SVG image is not supported and was replaced by a placeholder", spec.name)
        return add_placeholder(slide, spec, ctx, "SVG image")

    try:
        picture = slide.shapes.add_picture(
            BytesIO(data),
            ctx.emu(spec.left),
            ctx.emu(spec.top),
            width=ctx.emu(spec.width),
            height=ctx.emu(spec.height),
        )
    except (ValueError, OSError) as exc:
        ctx.report.warn("image-format", f"image could not be decoded ({exc})", spec.name)
        return add_placeholder(slide, spec, ctx, "image")

    set_name(picture, spec.name)

    if image_node.tag == "image":
        try:
            x = float(image_node.attrs.get("x", 0) or 0)
            y = float(image_node.attrs.get("y", 0) or 0)
            width = float(image_node.attrs.get("width", spec.width) or spec.width)
            height = float(image_node.attrs.get("height", spec.height) or spec.height)
        except ValueError:
            x = y = 0.0
            width, height = spec.width, spec.height
        if width > 0 and height > 0:
            crop_left = max(0.0, -x) / width
            crop_top = max(0.0, -y) / height
            crop_right = max(0.0, x + width - spec.width) / width
            crop_bottom = max(0.0, y + height - spec.height) / height
            total_x = crop_left + crop_right
            total_y = crop_top + crop_bottom
            if total_x >= 0.99:
                crop_left, crop_right = 0.0, 0.0
            if total_y >= 0.99:
                crop_top, crop_bottom = 0.0, 0.0
            picture.crop_left = max(0.0, min(0.95, crop_left))
            picture.crop_top = max(0.0, min(0.95, crop_top))
            picture.crop_right = max(0.0, min(0.95, crop_right))
            picture.crop_bottom = max(0.0, min(0.95, crop_bottom))

    set_transform_extras(picture, spec)
    try:
        picture.shadow.inherit = False
    except AttributeError:
        pass
    return picture


# --------------------------------------------------------------------------
# Tables
# --------------------------------------------------------------------------


def cell_lines(node: Node) -> list[str]:
    chunks: list[str] = []

    def walk(current: Node) -> None:
        for part in current.parts:
            if isinstance(part, str):
                chunks.append(part)
            elif part.tag == "br":
                chunks.append("\n")
            else:
                walk(part)

    walk(node)
    return "".join(chunks).split("\n")


def table_rows(table_node: Node) -> list[Node]:
    rows: list[Node] = []
    for section in table_node.children:
        if section.tag in ("thead", "tbody", "tfoot"):
            rows.extend(child for child in section.children if child.tag == "tr")
        elif section.tag == "tr":
            rows.append(section)
    return rows


def add_table(slide, spec: ShapeSpec, table_node: Node, ctx: Ctx):
    rows = table_rows(table_node)
    if not rows:
        ctx.report.warn("empty-table", "table has no rows and was skipped", spec.name)
        return None

    parsed: list[list[Node]] = []
    column_count = 0
    for row in rows:
        cells = [child for child in row.children if child.tag in ("td", "th")]
        parsed.append(cells)
        column_count = max(column_count, len(cells))
    if column_count == 0:
        ctx.report.warn("empty-table", "table has no cells and was skipped", spec.name)
        return None

    for cells in parsed:
        for cell in cells:
            if int(cell.attrs.get("colspan", "1") or 1) > 1 or int(cell.attrs.get("rowspan", "1") or 1) > 1:
                ctx.report.warn("table-merge", "merged cells are flattened into separate cells", spec.name)
                break

    graphic_frame = slide.shapes.add_table(
        len(parsed),
        column_count,
        ctx.emu(spec.left),
        ctx.emu(spec.top),
        ctx.emu(spec.width),
        ctx.emu(spec.height),
    )
    set_name(graphic_frame, spec.name)
    table = graphic_frame.table

    widths: list[float] = []
    colgroup = _direct_child(table_node, "colgroup")
    if colgroup is not None:
        for col in [child for child in colgroup.children if child.tag == "col"]:
            style = parse_style(col.attrs.get("style", ""))
            width = style.get("width", "")
            if width.endswith("%"):
                try:
                    widths.append(float(width[:-1]) / 100.0)
                except ValueError:
                    pass
    if len(widths) == column_count and sum(widths) > 0:
        total = sum(widths)
        for index, fraction in enumerate(widths):
            table.columns[index].width = Emu(int(round(spec.width * ctx.emu_per_px * fraction / total)))

    row_height = spec.height / max(1, len(parsed))
    for index in range(len(parsed)):
        table.rows[index].height = Emu(int(round(row_height * ctx.emu_per_px)))

    table.first_row = False
    table.horz_banding = False
    tbl_pr = table._tbl.tblPr
    style_id = tbl_pr.find(qn("a:tableStyleId"))
    if style_id is not None:
        style_id.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"

    for row_index, cells in enumerate(parsed):
        for column_index, cell_node in enumerate(cells):
            if row_index >= len(parsed) or column_index >= column_count:
                continue
            cell = table.cell(row_index, column_index)
            cell.margin_left = ctx.emu(4)
            cell.margin_right = ctx.emu(4)
            cell.margin_top = ctx.emu(2)
            cell.margin_bottom = ctx.emu(2)
            style = parse_style(cell_node.attrs.get("style", ""))
            cell.vertical_anchor = (
                MSO_ANCHOR.MIDDLE
                if style.get("vertical-align", "").lower() == "middle"
                else MSO_ANCHOR.TOP
            )
            background = parse_color(style.get("background") or style.get("background-color"))
            if background is not None:
                cell.fill.solid()
                cell.fill.fore_color.rgb = background.rgb_color()

            frame = cell.text_frame
            frame.word_wrap = True
            frame.clear()
            lines = cell_lines(cell_node) or [""]
            for line_index, line in enumerate(lines):
                paragraph = frame.paragraphs[0] if line_index == 0 else frame.add_paragraph()
                run = paragraph.add_run()
                run.text = line
                run.font.size = Pt(9)
                run.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
                if line.strip():
                    ctx.expected_text.append(line)
    return graphic_frame


# --------------------------------------------------------------------------
# Shape conversion
# --------------------------------------------------------------------------


def _flip_from_style(style: Optional[str]) -> tuple[bool, bool]:
    if not style:
        return False, False
    return "scaleX(-1)" in style.replace(" ", ""), "scaleY(-1)" in style.replace(" ", "")


def add_geometry_shape(slide, spec: ShapeSpec, primitive: Node, svg: Node, ctx: Ctx):
    tag = primitive.tag
    paint = parse_paint(primitive, ctx.report, spec.name)
    flip_h, flip_v = _flip_from_style(svg.attrs.get("style"))

    if tag == "line":
        try:
            x1 = float(primitive.attrs.get("x1", 0) or 0)
            y1 = float(primitive.attrs.get("y1", 0) or 0)
            x2 = float(primitive.attrs.get("x2", spec.width) or spec.width)
            y2 = float(primitive.attrs.get("y2", spec.height) or spec.height)
        except ValueError:
            x1, y1, x2, y2 = 0.0, 0.0, spec.width, spec.height
        begin_x = ctx.emu(spec.left + x1)
        begin_y = ctx.emu(spec.top + y1)
        end_x = ctx.emu(spec.left + x2)
        end_y = ctx.emu(spec.top + y2)
        shape = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, begin_x, begin_y, end_x, end_y)
        set_name(shape, spec.name)
        apply_line(shape.line, paint, ctx, spec.name)
        try:
            shape.shadow.inherit = False
        except AttributeError:
            pass
        return shape

    if tag == "path":
        segments = parse_path(primitive.attrs.get("d", ""))
        wedge = wedge_adjustment(segments, spec.width, spec.height)
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            ctx.emu(spec.left),
            ctx.emu(spec.top),
            ctx.emu(spec.width),
            ctx.emu(spec.height),
        )
        if wedge is not None:
            set_wedge_geometry(shape, wedge[0], wedge[1])
        else:
            add_custom_geometry(shape, segments, spec.width, spec.height)
    elif tag in ("polygon", "polyline"):
        try:
            values = [float(part) for part in re.split(r"[\s,]+", primitive.attrs.get("points", "").strip()) if part]
        except ValueError:
            values = []
        points = list(zip(values[0::2], values[1::2]))
        if len(points) < 2:
            ctx.report.warn("invalid-shape", "polygon has fewer than two points", spec.name)
            return add_placeholder(slide, spec, ctx, "shape")
        segments = [PathSegment("M", [points[0]])]
        segments.extend(PathSegment("L", [point]) for point in points[1:])
        if tag == "polygon":
            segments.append(PathSegment("Z", []))
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            ctx.emu(spec.left),
            ctx.emu(spec.top),
            ctx.emu(spec.width),
            ctx.emu(spec.height),
        )
        add_custom_geometry(shape, segments, spec.width, spec.height)
    elif tag == "rect":
        radius = css_px(primitive.attrs.get("rx"))
        if radius and radius > 0:
            shape = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                ctx.emu(spec.left),
                ctx.emu(spec.top),
                ctx.emu(spec.width),
                ctx.emu(spec.height),
            )
            shape.adjustments[0] = max(0.0, min(0.5, radius / min(spec.width, spec.height)))
        else:
            shape = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                ctx.emu(spec.left),
                ctx.emu(spec.top),
                ctx.emu(spec.width),
                ctx.emu(spec.height),
            )
    elif tag in ("ellipse", "circle"):
        shape = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            ctx.emu(spec.left),
            ctx.emu(spec.top),
            ctx.emu(spec.width),
            ctx.emu(spec.height),
        )
    else:
        ctx.report.warn("unsupported-shape", f"SVG element <{tag}> is not supported", spec.name)
        return add_placeholder(slide, spec, ctx, tag)

    set_name(shape, spec.name)
    set_transform_extras(shape, spec, flip_h=flip_h, flip_v=flip_v)
    style_shape(shape, paint, ctx, spec.name)
    return shape


def convert_shape(slide, node: Node, ctx: Ctx) -> int:
    spec = read_shape_spec(node, ctx.report)
    if spec is None:
        return 0

    text_div = _direct_child(node, "div", "text")
    svg = _direct_child(node, "svg")
    image = _direct_child(node, "img")
    table_node = _direct_child(node, "table")
    fallback = _direct_child(node, "div", "fallback")
    unsupported = node.attrs.get("data-unsupported")

    if unsupported or fallback is not None:
        kind = unsupported or "unsupported-shape"
        ctx.report.warn(kind, "shape geometry is a fallback; it became a dashed box", spec.name)
        shape = add_placeholder(slide, spec, ctx, fallback.text_content().strip() if fallback else kind)
        if text_div is not None:
            apply_text(shape, text_div, ctx, spec.name)
        return 1

    if table_node is not None:
        result = add_table(slide, spec, table_node, ctx)
        return 1 if result is not None else 0

    if image is not None and svg is None:
        add_picture(slide, spec, image, ctx)
        return 1

    if svg is not None:
        primitives = [
            child
            for child in svg.children
            if child.tag in _PRIMITIVE_TAGS
        ]
        if len(primitives) > 1:
            ctx.report.warn(
                "multiple-primitives",
                f"{len(primitives)} SVG primitives in one shape; only the first is converted",
                spec.name,
            )
        primitive = primitives[0] if primitives else find_primitive(svg)
        if primitive is not None and primitive.tag == "image":
            add_picture(slide, spec, primitive, ctx)
            return 1
        if primitive is not None:
            shape = add_geometry_shape(slide, spec, primitive, svg, ctx)
            if text_div is not None:
                apply_text(shape, text_div, ctx, spec.name)
            return 1

    if text_div is not None:
        shape = add_textbox(slide, spec, ctx)
        apply_text(shape, text_div, ctx, spec.name)
        return 1

    ctx.report.warn("empty-shape", "shape has neither geometry nor text and was skipped", spec.name)
    return 0


# --------------------------------------------------------------------------
# Slides
# --------------------------------------------------------------------------


def apply_background(slide, section: Node, ctx: Ctx, index: int) -> None:
    style = parse_style(section.attrs.get("style", ""))
    background = style.get("background") or style.get("background-color")
    fill = slide.background.fill
    color = parse_color(background)
    if color is not None:
        fill.solid()
        fill.fore_color.rgb = color.rgb_color()
        set_alpha(fill.fore_color, color.a)
        return
    gradient = parse_css_gradient(background)
    if gradient is not None:
        stops, angle = gradient
        if len(stops) > 2:
            ctx.report.warn(
                "gradient-stops",
                f"slide {index} has {len(stops)} gradient stops; the first and last are used",
            )
        apply_fill(fill, Paint(gradient=stops, gradient_angle=angle), ctx, f"slide {index}")
        return
    if background:
        ctx.report.warn(
            "background",
            f"background {background!r} is not a solid color; slide {index} uses white",
        )
    fill.solid()
    fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)


def write_notes(slide, paragraphs: list[str]) -> None:
    """Write the page's notes paragraphs into the rebuilt notes slide.

    A page without notes is left alone, so no notes part is created for it.
    A line feed inside a paragraph becomes a soft break, matching ``<br>``.
    """
    if not paragraphs:
        return
    frame = slide.notes_slide.notes_text_frame
    first = True
    for text in paragraphs:
        paragraph = frame.paragraphs[0] if first else frame.add_paragraph()
        paragraph.text = text.replace("\n", "\v")
        first = False


def verify_output(path: Path, slide_count: int, expected_text: list[str]) -> None:
    presentation = Presentation(str(path))
    if len(presentation.slides) != slide_count:
        raise ConversionError(
            f"output has {len(presentation.slides)} slides, expected {slide_count}"
        )
    actual_parts: list[str] = []
    for slide in presentation.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                actual_parts.append(shape.text_frame.text)
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        actual_parts.append(cell.text)
    actual = re.sub(r"\s+", "", "".join(actual_parts))
    missing = []
    for chunk in expected_text:
        needle = re.sub(r"\s+", "", chunk)
        if needle and needle not in actual:
            missing.append(chunk)
    if missing:
        preview = "; ".join(repr(item[:40]) for item in missing[:3])
        raise ConversionError(f"text verification failed; missing {len(missing)} run(s): {preview}")


# --------------------------------------------------------------------------
# Base merge
# --------------------------------------------------------------------------

# A page whose content the markup cannot express must never be rebuilt: the
# rebuild would replace a chart or a picture with a dashed box.
FROZEN_KINDS = frozenset({"unsupported-graphic-frame", "missing-image"})
DEGRADED_KINDS = frozenset(
    {"unsupported-preset", "group-rotation", "missing-transform", "vertical-text"}
)


def section_slot(section: Node) -> int:
    raw = (section.attrs.get("data-slide") or "").strip()
    if not raw.isdigit() or int(raw) < 1:
        raise ConversionError(
            f"section has no usable data-slide attribute (found {raw!r}); the contract requires a 1-based slot"
        )
    return int(raw)


def slide_grade(section: Node) -> tuple[str, list[str]]:
    """Grade a page from the markup alone, so both sides of the loop agree."""
    kinds = set((section.attrs.get("data-warnings") or "").split())
    frozen = bool(kinds & FROZEN_KINDS)
    degraded = bool(kinds & DEGRADED_KINDS)
    for node in section.find_all("div", "shape"):
        if node.attrs.get("data-unsupported"):
            if node.attrs.get("data-shape-type") in ("graphicframe", "picture"):
                frozen = True
            else:
                degraded = True
    if frozen:
        return "frozen", sorted(kinds)
    if degraded:
        return "degraded", sorted(kinds)
    return "clean", sorted(kinds)


def section_hidden(section: Node) -> bool:
    """Read the additive hidden marker written by slides-to-html."""
    return (section.attrs.get("data-hidden") or "").strip().lower() == "true"


def blank_layout(presentation):
    for layout in presentation.slide_layouts:
        if not list(layout.iter_cloneable_placeholders()):
            return layout
    raise ConversionError("base deck has no blank slide layout to rebuild into")


def clear_slide(slide) -> None:
    """Remove every shape from a slide, keeping its required scaffolding."""
    tree = slide.shapes._spTree
    for child in list(tree):
        if child.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
            continue
        tree.remove(child)


def use_layout(slide, layout) -> None:
    part = slide.part
    for r_id, rel in list(part.rels.items()):
        if rel.reltype == RT.SLIDE_LAYOUT:
            part.drop_rel(r_id)
            part.relate_to(layout.part, RT.SLIDE_LAYOUT)
            return


def _copy_run_properties(source_run, target_run) -> None:
    source = source_run._r.find(qn("a:rPr"))
    if source is None:
        return
    target = target_run._r
    for existing in target.findall(qn("a:rPr")):
        target.remove(existing)
    target.insert(0, copy.deepcopy(source))


def _rebuild_paragraph(paragraph, spec, ctx: Ctx, name: str) -> None:
    template = paragraph.runs[0] if paragraph.runs else None
    for run in list(paragraph.runs):
        run._r.getparent().remove(run._r)
    for line_break in list(paragraph._p.findall(qn("a:br"))):
        paragraph._p.remove(line_break)
    for run_spec in spec.runs:
        if run_spec.is_break:
            paragraph.add_line_break()
            continue
        run = paragraph.add_run()
        run.text = run_spec.text
        if template is not None:
            _copy_run_properties(template, run)
        if run_spec.text.strip():
            ctx.expected_text.append(run_spec.text)
    ctx.report.warn(
        "text-structure", "paragraph run structure changed; first run formatting was applied", name
    )


def patch_text_frame(frame, text_div: Node, ctx: Ctx, name: str) -> None:
    """Rewrite text in place, keeping each run's existing character formatting."""
    paragraphs = parse_text_div(text_div)
    if not paragraphs:
        for paragraph in list(frame.paragraphs)[1:]:
            paragraph._p.getparent().remove(paragraph._p)
        for run in list(frame.paragraphs[0].runs):
            run._r.getparent().remove(run._r)
        return
    while len(frame.paragraphs) > len(paragraphs):
        paragraph = frame.paragraphs[-1]._p
        paragraph.getparent().remove(paragraph)
    for index, spec in enumerate(paragraphs):
        target = frame.paragraphs[index] if index < len(frame.paragraphs) else frame.add_paragraph()
        desired = [run for run in spec.runs if not run.is_break]
        existing = list(target.runs)
        breaks = len(spec.runs) - len(desired)
        if desired and len(existing) == len(desired) and breaks == 0:
            for run, run_spec in zip(existing, desired):
                run.text = run_spec.text
                if run_spec.text.strip():
                    ctx.expected_text.append(run_spec.text)
        else:
            _rebuild_paragraph(target, spec, ctx, name)


def geometry_change(shape, node: Node, ctx: Ctx) -> Optional[str]:
    """Return a description of the first geometry field that differs, in px."""
    style = parse_style(node.attrs.get("style", ""))
    pairs = (
        ("left", shape.left),
        ("top", shape.top),
        ("width", shape.width),
        ("height", shape.height),
    )
    tolerance = ctx.emu_per_px
    for key, actual in pairs:
        value = css_px(style.get(key))
        if value is None:
            continue
        expected = value * ctx.emu_per_px
        if abs(expected - int(actual)) > tolerance:
            return f"{key}: html {value:g}px vs base {int(actual) / ctx.emu_per_px:.2f}px"
    return None


def patch_slide(slide, section: Node, ctx: Ctx, slot: int) -> int:
    """Write text back onto a degraded page; refuse every geometry change."""
    by_name: dict[str, object] = {}
    for shape in slide.shapes:
        by_name.setdefault(shape.name, shape)
    patched = 0
    geometry_errors: list[str] = []
    for node in section.children:
        if not (node.tag == "div" and "shape" in node.classes()):
            continue
        text_div = next(
            (child for child in node.children if child.tag == "div" and "text" in child.classes()),
            None,
        )
        if text_div is None:
            continue
        name = node.attrs.get("data-shape-name") or "Shape"
        target = by_name.get(name)
        if target is None:
            ctx.report.warn(
                "patch-missing",
                f'slide {slot}: base deck has no shape named "{name}"; its HTML text was not written back',
                name,
            )
            continue
        if not target.has_text_frame:
            ctx.report.warn("patch-not-text", f'slide {slot}: shape "{name}" has no text frame', name)
            continue
        delta = geometry_change(target, node, ctx)
        if delta is not None:
            geometry_errors.append(f'{name} ({delta})')
            continue
        patch_text_frame(target.text_frame, text_div, ctx, name)
        patched += 1
    if geometry_errors:
        raise ConversionError(
            f"slide {slot} is degraded, so its geometry may not change: " + "; ".join(geometry_errors)
        )
    if patched == 0:
        ctx.report.warn("patch-empty", f"slide {slot} is degraded but no text was written back", None)
    return patched


def merge_into_base(
    presentation,
    sections: list[Node],
    ctx: Ctx,
    selected: Optional[set[int]],
    allow_add: bool,
) -> list[dict]:
    """Apply edited pages to the base presentation, page by page."""
    base_count = len(presentation.slides)
    slots: dict[int, Node] = {}
    for section in sections:
        slot = section_slot(section)
        if slot in slots:
            raise ConversionError(f"duplicate data-slide {slot} in the HTML")
        slots[slot] = section

    actions: list[dict] = []
    for slot in sorted(slots):
        section = slots[slot]
        grade, kinds = slide_grade(section)
        if selected is not None and slot not in selected:
            actions.append({"slide": slot, "action": "untouched", "grade": grade, "kinds": kinds})
            continue
        if slot > base_count:
            if not allow_add:
                raise ConversionError(
                    f"slide {slot} is not in the base deck; pass --allow-add to append new pages"
                )
            if slot != base_count + 1:
                raise ConversionError(
                    f"slide {slot} would leave a hole; pages may only be appended in order"
                )
            slide = presentation.slides.add_slide(blank_layout(presentation))
            apply_background(slide, section, ctx, slot)
            for node in section.children:
                if node.tag == "div" and "shape" in node.classes():
                    convert_shape(slide, node, ctx)
            base_count += 1
            actions.append({"slide": slot, "action": "appended", "grade": grade, "kinds": kinds})
            continue
        slide = presentation.slides[slot - 1]
        if grade == "frozen":
            ctx.report.warn(
                "skipped-frozen",
                f"slide {slot} holds content the markup cannot express; it was kept from the base deck",
                None,
            )
            actions.append({"slide": slot, "action": "kept-frozen", "grade": grade, "kinds": kinds})
            continue
        if grade == "degraded":
            patch_slide(slide, section, ctx, slot)
            actions.append({"slide": slot, "action": "patched", "grade": grade, "kinds": kinds})
            continue
        clear_slide(slide)
        use_layout(slide, blank_layout(presentation))
        apply_background(slide, section, ctx, slot)
        for node in section.children:
            if node.tag == "div" and "shape" in node.classes():
                convert_shape(slide, node, ctx)
        actions.append({"slide": slot, "action": "rebuilt", "grade": grade, "kinds": kinds})

    missing = [slot for slot in range(1, base_count + 1) if slot not in slots]
    if missing:
        ctx.report.warn(
            "missing-slot",
            f"the HTML has no page for slot(s) {missing}; they were kept from the base deck",
            None,
        )
    return actions


def write_conversion_report(
    path: Path, mode: str, actions: list[dict], report: Report, base: Optional[Path], strict_failed: bool
) -> None:
    payload = {
        "contract": CONTRACT_VERSION,
        "generator": "html-to-slides 1.0",
        "mode": mode,
        "base": base.name if base is not None else None,
        "slides": actions,
        "warnings": [
            {"kind": kind, "message": message, "shape": shape}
            for kind, message, shape in report.warnings
        ],
        "strict_failed": strict_failed,
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(temporary, path)


def parse_selection(value: Optional[str], total: int) -> Optional[set[int]]:
    if value is None or value.strip().lower() == "all":
        return None
    if value.strip().lower() == "none":
        return set()
    selected: set[int] = set()
    for item in value.split(","):
        item = item.strip()
        if not item:
            continue
        if not item.isdigit():
            raise ConversionError(f"--slides expects page numbers, got {item!r}")
        selected.add(int(item))
    return selected


@dataclass
class DeckInput:
    root: Path
    sections: list[Node]
    files: dict[int, Path]
    title: str
    language: str
    notes: dict[int, list[str]]


def read_deck_dir(path: Path, report: "Report") -> DeckInput:
    """Read a deck directory, enforcing contract §7 before any conversion."""
    if not path.is_dir():
        raise ConversionError(
            f"input is not a deck directory: {path}\n"
            "a deck is <dir>/slides/slide-NNN/slide.html, one page per file; "
            "see docs/html-contract.md"
        )
    slides_dir = path / "slides"
    if not slides_dir.is_dir():
        raise ConversionError(f"{path}: missing slides/ directory")

    page_dirs: list[tuple[int, Path]] = []
    extras: list[str] = []
    for entry in sorted(slides_dir.iterdir(), key=lambda item: item.name):
        match = PAGE_DIR_RE.match(entry.name)
        if not match or not entry.is_dir():
            extras.append(entry.name)
            continue
        page_dirs.append((int(match.group(1)), entry))
    if extras:
        raise ConversionError(
            f"{slides_dir}: only slide-NNN directories are allowed, "
            f"found {', '.join(sorted(extras)[:5])}"
        )
    if not page_dirs:
        raise ConversionError(f"{slides_dir}: no slide-NNN page directories")
    page_dirs.sort(key=lambda item: item[0])

    sections: list[Node] = []
    files: dict[int, Path] = {}
    notes_by_slot: dict[int, list[str]] = {}
    contracts: set[str] = set()
    chrome: Optional[str] = None
    chrome_file: Optional[Path] = None
    title = path.name
    language = "en-US"
    for index, directory in page_dirs:
        page_file = directory / PAGE_FILE
        if not page_file.is_file():
            raise ConversionError(f"{directory}: missing {PAGE_FILE}")
        try:
            text = page_file.read_text(encoding="utf-8-sig")
        except UnicodeDecodeError as exc:
            raise ConversionError(f"cannot read {page_file} as UTF-8: {exc}") from exc
        root = parse_dom(text)
        found = root.find_all("section", "slide")
        if len(found) != 1:
            raise ConversionError(
                f'{page_file}: a page document holds exactly one <section class="slide">, '
                f"found {len(found)}"
            )
        section = found[0]
        slot = section_slot(section)
        if slot != index:
            raise ConversionError(
                f"{page_file}: data-slide is {slot} but the directory is {directory.name}"
            )
        if slot in files:
            raise ConversionError(f"{page_file}: duplicate page {slot}")
        html_node = root.first("html")
        declared = html_node.attrs.get("data-contract") if html_node is not None else None
        if declared is None:
            report.warn(
                "contract-missing",
                f"{page_file}: <html> has no data-contract attribute; "
                f"assuming contract version {CONTRACT_VERSION}",
            )
            declared = CONTRACT_VERSION
        elif declared.strip() != CONTRACT_VERSION:
            report.warn(
                "contract-version",
                f'{page_file}: declares contract version "{declared.strip()}", '
                f"this converter implements {CONTRACT_VERSION}",
            )
        contracts.add(declared.strip())
        style = STYLE_RE.search(text)
        page_chrome = style.group(1) if style else ""
        if chrome is None:
            chrome, chrome_file = page_chrome, page_file
        elif page_chrome != chrome:
            report.warn(
                "chrome-mismatch",
                f"{page_file}: <style> differs from {chrome_file}; "
                "every page must carry the same page chrome",
            )
        if not sections:
            node = root.first("title")
            if node is not None and node.text_content().strip():
                title = node.text_content().strip()
            if html_node is not None and html_node.attrs.get("lang"):
                language = html_node.attrs.get("lang")
        sections.append(section)
        files[slot] = page_file
        notes_by_slot[slot] = page_notes(root)
    if len(contracts) > 1:
        raise ConversionError(
            f"{path}: pages declare different data-contract values: {sorted(contracts)}"
        )
    return DeckInput(
        root=path,
        sections=sections,
        files=files,
        title=title,
        language=language,
        notes=notes_by_slot,
    )


def deck_canvas(deck: DeckInput) -> tuple[float, float]:
    """One canvas for the whole deck; a per-page size difference is an error."""
    styles = [parse_style(section.attrs.get("style", "")) for section in deck.sections]
    width = css_px(styles[0].get("width")) or DEFAULT_CANVAS_WIDTH
    height = css_px(styles[0].get("height")) or (width * 9.0 / 16.0)
    first = deck.sections[0]
    for section, style in zip(deck.sections[1:], styles[1:]):
        other_width = css_px(style.get("width")) or 0.0
        other_height = css_px(style.get("height")) or 0.0
        if (other_width and abs(other_width - width) > 1) or (
            other_height and abs(other_height - height) > 1
        ):
            raise ConversionError(
                f"{deck.files[section_slot(section)]}: canvas "
                f"{other_width:g}x{other_height:g}px does not match "
                f"{deck.files[section_slot(first)]} ({width:g}x{height:g}px); "
                "every page must declare the same canvas size"
            )
    return width, height


def grades_payload(deck: DeckInput) -> dict:
    """Per-page grade, hidden, and ordering facts without converting a deck.

    Slides Desk calls this before a rebuild so it can refuse a conversion that
    would silently replace a chart or an unreadable picture with a fallback.
    """
    pages = []
    for section in deck.sections:
        slot = section_slot(section)
        grade, kinds = slide_grade(section)
        pages.append(
            {
                "slide": slot,
                "file": deck.files[slot].relative_to(deck.root).as_posix(),
                "grade": grade,
                "kinds": kinds,
                "hidden": section_hidden(section),
            }
        )
    return {"slides": len(deck.sections), "pages": pages}


def convert_file(
    input_path: Path,
    output_path: Path,
    *,
    base: Optional[Path] = None,
    slides: Optional[str] = None,
    allow_add: bool = False,
    report_path: Optional[Path] = None,
    force: bool = False,
    strict: bool = False,
    quiet: bool = False,
) -> int:
    if not input_path.is_dir():
        raise ConversionError(
            f"input is not a deck directory: {input_path}\n"
            "a deck is <dir>/slides/slide-NNN/slide.html, one page per file; "
            "see docs/html-contract.md"
        )
    if output_path.exists() and not force:
        raise ConversionError(f"output exists: {output_path} (pass --force to replace it)")

    report = Report()
    deck = read_deck_dir(input_path, report)
    sections = deck.sections
    title = deck.title
    language = deck.language
    width_px, height_px = deck_canvas(deck)

    actions: list[dict] = []
    if base is not None:
        if not base.is_file():
            raise ConversionError(f"base deck not found: {base}")
        presentation = Presentation(str(base))
        base_ratio = presentation.slide_width / presentation.slide_height
        html_ratio = width_px / height_px
        if abs(base_ratio - html_ratio) > 0.005 * base_ratio:
            raise ConversionError(
                "slide-size-mismatch: base deck is %.4f:1 but the HTML canvas is %.4f:1"
                % (base_ratio, html_ratio)
            )
        emu_per_px = presentation.slide_width / width_px
        if abs(height_px * emu_per_px - presentation.slide_height) > 2 * emu_per_px:
            raise ConversionError(
                "slide-size-mismatch: the HTML canvas height does not match the base deck"
            )
        ctx = Ctx(
            emu_per_px=emu_per_px,
            pt_per_px=emu_per_px / EMU_PER_PT,
            report=report,
            language=language or "en-US",
        )
        selected = parse_selection(slides, len(sections))
        if selected is not None:
            missing = sorted(slot for slot in selected if slot not in deck.files)
            if missing:
                raise ConversionError(
                    f"--slides names page(s) the deck directory does not have: {missing}"
                )
        if selected is not None and not selected:
            output_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(base, output_path)
            report.emit()
            if report_path is not None:
                write_conversion_report(report_path, "base-copy", [], report, base, False)
            if not quiet:
                print(f"slides: {len(presentation.slides)} (no page changed; base copied verbatim)")
                print(f"output: {output_path}")
            return 0
        actions = merge_into_base(presentation, sections, ctx, selected, allow_add)
        mode = "merge"
        converted = sum(1 for action in actions if action["action"] in ("rebuilt", "appended"))
    else:
        emu_per_px = SLIDE_WIDTH_EMU / width_px
        ctx = Ctx(
            emu_per_px=emu_per_px,
            pt_per_px=emu_per_px / EMU_PER_PT,
            report=report,
            language=language or "en-US",
        )
        presentation = Presentation()
        presentation.slide_width = Emu(SLIDE_WIDTH_EMU)
        presentation.slide_height = Emu(int(round(height_px * emu_per_px)))
        presentation.core_properties.title = title
        presentation.core_properties.subject = "Converted from HTML by html-to-slides"
        # Slides Desk builds in page order, so a desk with deleted pages
        # compresses instead of being refused. The original page numbers ride
        # along as source_slide for the caller's mapping.
        converted = 0
        for index, section in enumerate(sections, start=1):
            slot = section_slot(section)
            slide = presentation.slides.add_slide(presentation.slide_layouts[6])
            grade, kinds = slide_grade(section)
            hidden = section_hidden(section)
            if hidden:
                slide._element.set("show", "0")
            apply_background(slide, section, ctx, index)
            for node in section.children:
                if node.tag == "div" and "shape" in node.classes():
                    converted += convert_shape(slide, node, ctx)
            write_notes(slide, deck.notes.get(slot, []))
            actions.append(
                {
                    "slide": index,
                    "source_slide": slot,
                    "action": "created",
                    "grade": grade,
                    "kinds": kinds,
                    "hidden": hidden,
                }
            )
        mode = "build"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    temporary = output_path.with_name(output_path.name + ".tmp")
    try:
        presentation.save(str(temporary))
        verify_output(temporary, len(presentation.slides), ctx.expected_text)
        os.replace(temporary, output_path)
    finally:
        if temporary.exists():
            try:
                temporary.unlink()
            except OSError:
                pass

    report.emit()
    strict_failed = bool(strict and report.warnings)
    if report_path is not None:
        write_conversion_report(report_path, mode, actions, report, base, strict_failed)
    if not quiet:
        print(f"slides: {len(presentation.slides)}")
        if mode == "merge":
            counts: dict[str, int] = {}
            for action in actions:
                counts[action["action"]] = counts.get(action["action"], 0) + 1
            detail = ", ".join(f"{name} {count}" for name, count in sorted(counts.items()))
            print(f"merged: {detail}")
        else:
            print(f"shapes: {converted}")
        print(f"warnings: {len(report.warnings)}")
        print(f"output: {output_path}")
    if strict_failed:
        return 2
    return 0


def count_slides(input_path: Path) -> int:
    return len(read_deck_dir(input_path, Report()).sections)


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        prog="html_to_pptx.py",
        description="Convert a deck directory of ppt-like HTML pages into an editable PowerPoint deck.",
    )
    parser.add_argument(
        "input",
        type=Path,
        help="input deck directory (slides/slide-NNN/slide.html, one page per file)",
    )
    parser.add_argument("-o", "--output", type=Path, help="output .pptx path (default: the deck name with .pptx)")
    parser.add_argument("--base", type=Path, metavar="PPTX", help="merge into this deck instead of building a new one")
    parser.add_argument(
        "--slides",
        metavar="LIST",
        help='pages to apply: "all" (default), "none", or page numbers such as 2,5',
    )
    parser.add_argument(
        "--allow-add",
        action="store_true",
        help="append pages that do not exist in the base deck (write-back never deletes pages)",
    )
    parser.add_argument("--report", type=Path, metavar="JSON", help="write a per-slide conversion report")
    parser.add_argument("--force", action="store_true", help="replace the output file if it exists")
    parser.add_argument("--count", action="store_true", help="print the number of slides and exit")
    parser.add_argument(
        "--grades",
        action="store_true",
        help="print per-page grade, hidden, and ordering facts as JSON and exit",
    )
    parser.add_argument("--strict", action="store_true", help="exit with status 2 when warnings were emitted")
    parser.add_argument("--quiet", action="store_true", help="suppress the summary")
    parser.add_argument("--version", action="version", version="html-to-slides 1.0")
    args = parser.parse_args(argv)

    try:
        if args.count:
            print(count_slides(args.input))
            return 0
        if args.grades:
            report = Report()
            deck = read_deck_dir(args.input, report)
            report.emit()
            print(json.dumps(grades_payload(deck), ensure_ascii=False))
            return 0
        output = args.output or args.input.parent / (args.input.name + ".pptx")
        return convert_file(
            args.input,
            output,
            base=args.base,
            slides=args.slides,
            allow_add=args.allow_add,
            report_path=args.report,
            force=args.force,
            strict=args.strict,
            quiet=args.quiet,
        )
    except ConversionError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
