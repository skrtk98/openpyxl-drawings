"""Types and XML helpers shared by shapes and images.

All lengths are in EMU (English Metric Units; 914400 EMU = 1 inch).

Attributes:
    AnchorKind: How a drawing object is anchored to the sheet.
"""

from collections.abc import Iterator
from dataclasses import dataclass
from typing import Any, Literal

from openpyxl.utils import get_column_letter

AnchorKind = Literal["oneCell", "twoCell", "absolute"]

XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"

ANCHOR_KINDS: dict[str, AnchorKind] = {
    f"{XDR}oneCellAnchor": "oneCell",
    f"{XDR}twoCellAnchor": "twoCell",
    f"{XDR}absoluteAnchor": "absolute",
}
TRUE = {"1", "true"}


@dataclass(frozen=True, slots=True)
class Point:
    """A position in EMU.

    Attributes:
        x: Horizontal position.
        y: Vertical position.
    """

    x: int
    y: int


@dataclass(frozen=True, slots=True)
class Size:
    """An extent in EMU.

    Attributes:
        width: Horizontal extent.
        height: Vertical extent.
    """

    width: int
    height: int


@dataclass(frozen=True, slots=True)
class CellMarker:
    """A cell position of an anchor.

    Attributes:
        row: 1-based row index, like ``Cell.row``.
        column: 1-based column index, like ``Cell.column``.
        row_offset: Offset from the top edge of the cell, in EMU.
        column_offset: Offset from the left edge of the cell, in EMU.
    """

    row: int
    column: int
    row_offset: int = 0
    column_offset: int = 0

    @property
    def coordinate(self) -> str:
        """str: The cell coordinate in A1 notation, e.g. ``"B2"``."""
        return f"{get_column_letter(self.column)}{self.row}"


@dataclass(frozen=True, slots=True)
class Anchor:
    """Where a top-level shape or picture is placed on the sheet.

    Which attributes are set depends on ``kind``: ``twoCell`` uses ``start``
    and ``end``, ``oneCell`` uses ``start`` and ``size``, and ``absolute``
    uses ``position`` and ``size``.

    Attributes:
        kind: The anchor type.
        start: The cell the shape starts at (``xdr:from``).
        end: The cell the shape ends at (``xdr:to``).
        position: The absolute position on the sheet (``xdr:pos``).
        size: The extent of the shape (``xdr:ext``).
        edit_as: How the shape moves and resizes with cells (``editAs``),
            e.g. ``"oneCell"``, ``"absolute"``.
    """

    kind: AnchorKind
    start: CellMarker | None = None
    end: CellMarker | None = None
    position: Point | None = None
    size: Size | None = None
    edit_as: str | None = None


@dataclass(frozen=True, slots=True)
class Transform:
    """The 2D transform of a shape or picture (``a:xfrm``).

    Attributes:
        offset: Position of the shape.
        size: Extent of the shape.
        rotation: Clockwise rotation, in degrees.
        flip_horizontal: Whether the shape is flipped horizontally.
        flip_vertical: Whether the shape is flipped vertically.
        child_offset: Groups only. Origin of the children's coordinate space.
        child_size: Groups only. Extent of the children's coordinate space.
    """

    offset: Point | None = None
    size: Size | None = None
    rotation: float = 0.0
    flip_horizontal: bool = False
    flip_vertical: bool = False
    child_offset: Point | None = None
    child_size: Size | None = None


def _children(parent: Any) -> Iterator[Any]:
    """Iterates over child elements, looking through ``mc:AlternateContent``.

    Args:
        parent: The element whose children to iterate over.

    Yields:
        Each child element. For ``mc:AlternateContent``, the children of its
        ``mc:Choice`` (or ``mc:Fallback`` if there is no Choice) instead.
    """
    for child in parent:
        if not isinstance(child.tag, str):  # comments / PIs under lxml
            continue
        if child.tag == f"{MC}AlternateContent":
            branch = child.find(f"{MC}Choice")
            if branch is None:
                branch = child.find(f"{MC}Fallback")
            if branch is not None:
                yield from _children(branch)
        else:
            yield child


def _local(tag: str) -> str:
    """Returns the local name of a namespaced tag, e.g. ``"solidFill"``."""
    return tag.rsplit("}", 1)[-1]


def _int(value: str | None, default: int = 0) -> int:
    """Converts an attribute or text value to int, or returns ``default`` if missing."""
    return default if value is None else int(value)


def _point(element: Any, x: str = "x", y: str = "y") -> Point | None:
    """Reads a Point from the ``x`` / ``y`` attributes, or ``None`` if no element."""
    if element is None:
        return None
    return Point(_int(element.get(x)), _int(element.get(y)))


def _size(element: Any) -> Size | None:
    """Reads a Size from the ``cx`` / ``cy`` attributes, or ``None`` if no element."""
    if element is None:
        return None
    return Size(_int(element.get("cx")), _int(element.get("cy")))


def _marker(element: Any) -> CellMarker | None:
    """Reads an ``xdr:from`` / ``xdr:to`` marker, converting to 1-based indexes."""
    if element is None:
        return None
    return CellMarker(
        row=_int(element.findtext(f"{XDR}row")) + 1,
        column=_int(element.findtext(f"{XDR}col")) + 1,
        row_offset=_int(element.findtext(f"{XDR}rowOff")),
        column_offset=_int(element.findtext(f"{XDR}colOff")),
    )


def _anchor(element: Any, kind: AnchorKind) -> Anchor:
    """Reads the placement of an anchor element.

    Args:
        element: An ``xdr:oneCellAnchor``, ``xdr:twoCellAnchor`` or
            ``xdr:absoluteAnchor`` element.
        kind: The anchor type of ``element``.

    Returns:
        The anchor.
    """
    return Anchor(
        kind=kind,
        start=_marker(element.find(f"{XDR}from")),
        end=_marker(element.find(f"{XDR}to")),
        position=_point(element.find(f"{XDR}pos")),
        size=_size(element.find(f"{XDR}ext")),
        edit_as=element.get("editAs"),
    )


def _transform(xfrm: Any) -> Transform | None:
    """Reads an ``a:xfrm`` element, or returns ``None`` if there is none."""
    if xfrm is None:
        return None
    return Transform(
        offset=_point(xfrm.find(f"{A}off")),
        size=_size(xfrm.find(f"{A}ext")),
        rotation=_int(xfrm.get("rot")) / 60000,
        flip_horizontal=xfrm.get("flipH") in TRUE,
        flip_vertical=xfrm.get("flipV") in TRUE,
        child_offset=_point(xfrm.find(f"{A}chOff")),
        child_size=_size(xfrm.find(f"{A}chExt")),
    )
