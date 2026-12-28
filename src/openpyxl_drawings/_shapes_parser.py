"""Parse a SpreadsheetML drawing part (``xl/drawings/drawingN.xml``) into shapes.

Works on both xml.etree and lxml elements, whichever openpyxl's
``fromstring`` returns.
"""

from collections.abc import Iterator
from typing import Any

from ._common import (
    ANCHOR_KINDS,
    TRUE,
    XDR,
    A,
    Anchor,
    _anchor,
    _children,
    _local,
    _transform,
)
from ._text import parse_text_body
from .shapes import Color, DrawingShape, Fill, Line, ShapeKind

# shape tag -> (kind, non-visual properties tag, visual properties tag)
SHAPE_TAGS: dict[str, tuple[ShapeKind, str, str]] = {
    f"{XDR}sp": ("shape", f"{XDR}nvSpPr", f"{XDR}spPr"),
    f"{XDR}cxnSp": ("connector", f"{XDR}nvCxnSpPr", f"{XDR}spPr"),
    f"{XDR}grpSp": ("group", f"{XDR}nvGrpSpPr", f"{XDR}grpSpPr"),
}
FILL_KINDS = {"noFill", "solidFill", "gradFill", "pattFill", "blipFill", "grpFill"}


def parse_shapes(root: Any) -> list[DrawingShape]:
    """Parses the shapes of a drawing part.

    Pictures and chart frames are skipped.

    Args:
        root: The parsed root element of the drawing part.

    Returns:
        The top-level shapes, in document order. Shapes inside groups are in
        their group's ``children``.
    """
    shapes: list[DrawingShape] = []
    for element in _children(root):
        kind = ANCHOR_KINDS.get(element.tag)
        if kind is None:
            continue
        anchor = _anchor(element, kind)
        shapes.extend(_shapes(element, anchor))
    return shapes


def _shapes(parent: Any, anchor: Anchor) -> Iterator[DrawingShape]:
    """Iterates over the shapes directly under an anchor or group.

    Args:
        parent: An anchor or ``xdr:grpSp`` element.
        anchor: The anchor to give each shape.

    Yields:
        Each shape, with its group members parsed recursively.
    """
    for element in _children(parent):
        if element.tag in SHAPE_TAGS:
            yield _shape(element, anchor)


def _shape(element: Any, anchor: Anchor) -> DrawingShape:
    """Parses a single shape element.

    Args:
        element: An ``xdr:sp``, ``xdr:cxnSp`` or ``xdr:grpSp`` element.
        anchor: The anchor of the top-level shape containing ``element``.

    Returns:
        The shape, including its group members if it is a group.
    """
    kind, nv_tag, props_tag = SHAPE_TAGS[element.tag]
    nv = element.find(nv_tag)
    info = nv.find(f"{XDR}cNvPr") if nv is not None else None
    meta = {} if info is None else info.attrib
    shape_props = nv.find(f"{XDR}cNvSpPr") if nv is not None else None
    if kind == "shape" and shape_props is not None and shape_props.get("txBox") in TRUE:
        kind = "text_box"

    props = element.find(props_tag)
    geometry = None
    line = None
    if props is not None:
        if props.find(f"{A}custGeom") is not None:
            geometry = "custom"
        elif (preset := props.find(f"{A}prstGeom")) is not None:
            geometry = preset.get("prst")
        if (ln := props.find(f"{A}ln")) is not None:
            dash = ln.find(f"{A}prstDash")
            width = ln.get("w")
            line = Line(
                width=int(width) if width is not None else None,
                dash=dash.get("val") if dash is not None else None,
                fill=_fill(ln),
            )

    text_body = parse_text_body(element.find(f"{XDR}txBody"))
    return DrawingShape(
        id=int(meta["id"]) if "id" in meta else None,
        name=meta.get("name", ""),
        kind=kind,
        anchor=anchor,
        text=None if text_body is None else text_body.text,
        html=None if text_body is None else text_body.html,
        description=meta.get("descr"),
        hidden=meta.get("hidden") in TRUE,
        geometry=geometry,
        transform=_transform(props.find(f"{A}xfrm") if props is not None else None),
        fill=_fill(props),
        line=line,
        children=tuple(_shapes(element, anchor)) if kind == "group" else (),
    )


def _fill(parent: Any) -> Fill | None:
    """Reads the fill set directly on an element.

    Args:
        parent: An ``xdr:spPr`` or ``a:ln`` element, or ``None``.

    Returns:
        The first fill found, or ``None`` if there is none.
    """
    if parent is None:
        return None
    for child in parent:
        if not isinstance(child.tag, str):
            continue
        kind = _local(child.tag)
        if kind not in FILL_KINDS:
            continue
        color = None
        if kind == "solidFill":
            color_el = next((c for c in child if isinstance(c.tag, str)), None)
            if color_el is not None:
                color = Color(
                    kind=_local(color_el.tag),
                    value=color_el.get("val"),
                    transforms=tuple((_local(t.tag), t.get("val")) for t in color_el if isinstance(t.tag, str)),
                )
        return Fill(kind=kind, color=color)
    return None
