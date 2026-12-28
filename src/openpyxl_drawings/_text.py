"""Read a shape's text body (``xdr:txBody``) as plain text and as HTML.

The HTML is a fragment of ``<p>`` and ``<span>`` elements whose inline CSS
comes from ``a:rPr`` and ``a:pPr/a:defRPr``. Only properties set directly on
the shape are read: theme colors (``schemeClr``), theme font references
(``+mn-lt`` and the like) and inherited list styles are not resolved.
"""

import math
import re
from dataclasses import dataclass
from html import escape
from typing import Any

from ._common import TRUE, A, _local

_ALIGNMENTS = {
    "l": "left",
    "ctr": "center",
    "r": "right",
    "just": "justify",
    "justLow": "justify",
    "dist": "justify",
    "thaiDist": "justify",
}
_HEX_COLOR = re.compile(r"[0-9A-Fa-f]{6}")
_PERCENT = re.compile(r"([+-]?\d+(?:\.\d+)?)%")
_FILL_TAGS = {"noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"}
_MIN_SIZE = 100  # 1 pt
_MAX_SIZE = 400000  # 4000 pt, the DrawingML ST_TextFontSize range


class _Unset:
    """Marks a property that the run properties do not mention at all."""

    __slots__ = ()


_UNSET = _Unset()

# A run property value: ``_UNSET`` (inherit), ``None`` (set, but not resolved
# to a CSS value) or a resolved CSS value.
_Value = str | None | _Unset


@dataclass(frozen=True, slots=True)
class TextBody:
    """The text body of a shape.

    Attributes:
        text: Paragraphs joined by ``"\n"``, with line breaks (``a:br``)
            and fields (``a:fld``) kept.
        html: HTML fragment with inline styles.
    """

    text: str
    html: str


@dataclass(frozen=True, slots=True)
class _RunStyle:
    size: int | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: str | None = None
    strike: bool | None = None
    color: _Value = _UNSET
    latin: _Value = _UNSET
    ea: _Value = _UNSET
    cs: _Value = _UNSET
    baseline: int | None = None


def parse_text_body(body: Any) -> TextBody | None:
    """Reads an ``xdr:txBody`` element, or returns ``None`` if there is none."""
    if body is None:
        return None
    paragraphs = body.findall(f"{A}p")
    return TextBody(
        text="\n".join(_paragraph_text(p) for p in paragraphs),
        html="".join(_paragraph_html(p) for p in paragraphs),
    )


def _paragraph_text(paragraph: Any) -> str:
    r"""Joins the text runs and fields of an ``a:p``, turning ``a:br`` into ``"\n"``."""
    parts = []
    for child in paragraph:
        if child.tag == f"{A}br":
            parts.append("\n")
        elif child.tag in (f"{A}r", f"{A}fld"):
            parts.append(child.findtext(f"{A}t", default=""))
    return "".join(parts)


def _paragraph_html(paragraph: Any) -> str:
    """Renders an ``a:p`` as a ``<p>`` element with styled ``<span>`` runs."""
    ppr = paragraph.find(f"{A}pPr")
    default = _run_style(ppr.find(f"{A}defRPr") if ppr is not None else None)
    preserve_space = False
    inner: list[str] = []
    for child in paragraph:
        tag = child.tag
        if not isinstance(tag, str):
            continue
        if tag == f"{A}br":
            inner.append("<br>")
        elif tag in (f"{A}r", f"{A}fld"):
            text = child.findtext(f"{A}t", default="")
            if _needs_preserve(text):
                preserve_space = True
            content = escape(text)
            if not content:
                continue
            css = _css(_merge(default, _run_style(child.find(f"{A}rPr"))))
            if css:
                inner.append(f'<span style="{escape(css, quote=True)}">{content}</span>')
            else:
                inner.append(content)
    if not inner:
        inner.append("<br>")
    align = None if ppr is None else _ALIGNMENTS.get(ppr.get("algn") or "")
    props: list[str] = []
    if align:
        props.append(f"text-align: {align}")
    if preserve_space:
        props.append("white-space: pre-wrap")
    style_attr = f' style="{"; ".join(props)}"' if props else ""
    return f"<p{style_attr}>{''.join(inner)}</p>"


def _needs_preserve(text: str) -> bool:
    """Whether HTML would collapse whitespace that this text contains."""
    return text != text.strip() or "  " in text or "\n" in text or "\r" in text or "\t" in text


def _run_style(element: Any) -> _RunStyle:
    """Reads the run properties of an ``a:rPr`` or ``a:defRPr`` element."""
    if element is None:
        return _RunStyle()
    strike = element.get("strike")
    return _RunStyle(
        size=_size(element.get("sz")),
        bold=_bool_attr(element, "b"),
        italic=_bool_attr(element, "i"),
        underline=element.get("u"),
        strike=None if strike is None else strike != "noStrike",
        color=_color(element),
        latin=_font(element, "latin"),
        ea=_font(element, "ea"),
        cs=_font(element, "cs"),
        baseline=_baseline(element.get("baseline")),
    )


def _bool_attr(element: Any, name: str) -> bool | None:
    value = element.get(name)
    return None if value is None else value in TRUE


def _size(value: str | None) -> int | None:
    """Reads a font size in 1/100 pt, ignoring unparseable values."""
    if value is None:
        return None
    try:
        size = int(value)
    except ValueError:
        return None
    return size if _MIN_SIZE <= size <= _MAX_SIZE else None


def _baseline(value: str | None) -> int | None:
    """Reads a baseline offset in 1/1000 percent, accepting ``"30%"`` as well as integers."""
    if value is None:
        return None
    match = _PERCENT.fullmatch(value)
    if match is not None:
        offset = float(match.group(1)) * 1000
        if not math.isfinite(offset):
            return None
        return round(offset)
    try:
        return int(value)
    except ValueError:
        return None


def _hex_color(value: str | None) -> str | None:
    if value is None or _HEX_COLOR.fullmatch(value) is None:
        return None
    return f"#{value}"


def _color(element: Any) -> _Value:
    """Reads a color from ``a:solidFill`` as CSS.

    Returns ``_UNSET`` when no fill element is present, and ``None`` when a
    fill is present but is not an sRGB or system color that can be resolved.
    """
    for fill in element:
        tag = fill.tag
        if not isinstance(tag, str) or _local(tag) not in _FILL_TAGS:
            continue
        if _local(tag) != "solidFill":
            return None
        for child in fill:
            child_tag = child.tag
            if not isinstance(child_tag, str):
                continue
            name = _local(child_tag)
            if name in ("srgbClr", "sysClr"):
                # Color modifiers such as alpha, tint or lumMod are not applied.
                if len(child):
                    return None
                return _hex_color(child.get("val")) if name == "srgbClr" else _hex_color(child.get("lastClr"))
            return None
        return None
    return _UNSET


def _font(element: Any, script: str) -> _Value:
    """Reads the typeface of ``a:latin``, ``a:ea`` or ``a:cs``.

    Returns ``_UNSET`` when the element is absent, and ``None`` when the
    typeface is a theme reference (starting with ``+``).
    """
    node = element.find(f"{A}{script}")
    if node is None:
        return _UNSET
    typeface = node.get("typeface")
    if not typeface or typeface.startswith("+"):
        return None
    return str(typeface)


def _pick(override: _Value, base: _Value) -> str | None:
    """Resolves one property, letting an explicit unresolved value override ``base``."""
    value = base if isinstance(override, _Unset) else override
    return None if isinstance(value, _Unset) else value


def _merge(base: _RunStyle, override: _RunStyle) -> _RunStyle:
    """Applies explicit run properties over the paragraph's default run properties."""
    return _RunStyle(
        size=override.size if override.size is not None else base.size,
        bold=override.bold if override.bold is not None else base.bold,
        italic=override.italic if override.italic is not None else base.italic,
        underline=override.underline if override.underline is not None else base.underline,
        strike=override.strike if override.strike is not None else base.strike,
        color=_pick(override.color, base.color),
        latin=_pick(override.latin, base.latin),
        ea=_pick(override.ea, base.ea),
        cs=_pick(override.cs, base.cs),
        baseline=override.baseline if override.baseline is not None else base.baseline,
    )


def _css(style: _RunStyle) -> str:
    """Builds the CSS declarations for a run style."""
    props: list[str] = []
    if style.size is not None:
        props.append(f"font-size: {style.size / 100:g}pt")
    if style.bold is not None:
        props.append("font-weight: " + ("bold" if style.bold else "normal"))
    if style.italic is not None:
        props.append("font-style: " + ("italic" if style.italic else "normal"))
    decoration = _decoration(style)
    if decoration:
        props.append(f"text-decoration: {decoration}")
    if isinstance(style.color, str):
        props.append(f"color: {style.color}")
    fonts = [f for f in (style.latin, style.ea, style.cs) if isinstance(f, str)]
    if fonts:
        props.append("font-family: " + ", ".join(_quote_font(f) for f in fonts))
    if style.baseline:
        props.append("vertical-align: " + ("super" if style.baseline > 0 else "sub"))
    return "; ".join(props)


def _decoration(style: _RunStyle) -> str:
    lines = []
    if style.underline is not None and style.underline != "none":
        lines.append("underline")
    if style.strike:
        lines.append("line-through")
    if not lines:
        return ""
    parts = [" ".join(lines)]
    if style.underline == "dbl":
        parts.append("double")
    return " ".join(parts)


def _quote_font(name: str) -> str:
    """Quotes a font family name as a CSS string.

    Font names are always quoted: unquoted names must be identifiers, which
    excludes names with leading digits, CSS keywords and punctuation.
    """
    escaped = []
    for ch in name:
        code = ord(ch)
        if ch in ("\\", "'"):
            escaped.append("\\" + ch)
        elif code < 0x20 or code == 0x7F:
            escaped.append(f"\\{code:x} ")
        else:
            escaped.append(ch)
    return "'" + "".join(escaped) + "'"
