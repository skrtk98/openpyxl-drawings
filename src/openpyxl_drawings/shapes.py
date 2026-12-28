"""Read-only data model for DrawingML shapes on a worksheet.

All lengths are in EMU (English Metric Units; 914400 EMU = 1 inch).

Attributes:
    ShapeKind: What kind of drawing object a shape is.
"""

from collections.abc import Iterator
from dataclasses import dataclass, field
from typing import Literal

from ._common import Anchor, Transform

ShapeKind = Literal["shape", "text_box", "connector", "group"]


@dataclass(frozen=True, slots=True)
class Color:
    """A DrawingML color.

    Attributes:
        kind: The color element, e.g. ``"srgbClr"``, ``"schemeClr"``, ``"sysClr"``.
        value: Its ``val`` attribute, e.g. ``"FF0000"`` or ``"accent1"``.
        transforms: Color modifiers as ``(name, val)`` pairs,
            e.g. ``(("lumMod", "75000"),)``.
    """

    kind: str
    value: str | None
    transforms: tuple[tuple[str, str | None], ...] = ()


@dataclass(frozen=True, slots=True)
class Fill:
    """A fill set explicitly on a shape or line.

    Attributes:
        kind: ``"noFill"``, ``"solidFill"``, ``"gradFill"``, ``"pattFill"``,
            ``"blipFill"`` or ``"grpFill"``.
        color: The color of a ``solidFill``; ``None`` for other kinds.
    """

    kind: str
    color: Color | None = None


@dataclass(frozen=True, slots=True)
class Line:
    """The outline of a shape (``a:ln``).

    Attributes:
        width: Line width, in EMU.
        dash: Preset dash style, e.g. ``"dash"``.
        fill: Fill of the line.
    """

    width: int | None = None
    dash: str | None = None
    fill: Fill | None = None


@dataclass(frozen=True, slots=True)
class DrawingShape:
    r"""A shape, text box, connector or group drawn on a worksheet.

    ``fill`` and ``line`` hold only what the shape sets explicitly; values
    that come from the theme style (``xdr:style``) are not resolved.

    Attributes:
        id: The shape id (``cNvPr/@id``).
        name: The shape name shown in Excel, e.g. ``"TextBox 1"``.
        kind: What kind of drawing object this is.
        anchor: The anchor of the top-level shape. Shapes inside a group
            share their group's anchor.
        text: Paragraphs joined by ``"\n"``, with line breaks (``a:br``)
            and fields (``a:fld``) kept; ``None`` if there is no text body.
        html: HTML fragment of the text body with inline styles for font
            size, weight, italic, underline, strike, color, font family and
            baseline; ``None`` if there is no text body. Colors from
            ``schemeClr`` and theme font references are not resolved.
        description: Alternative text (``cNvPr/@descr``).
        hidden: Whether the shape is hidden.
        geometry: The preset geometry such as ``"rect"``, ``"custom"`` for
            custom geometry, or ``None``.
        transform: Position, size, rotation and flips of the shape.
        fill: Fill of the shape.
        line: Outline of the shape.
        children: Shapes inside a group; empty for other kinds.
    """

    id: int | None
    name: str
    kind: ShapeKind
    anchor: Anchor
    text: str | None = None
    html: str | None = field(default=None, kw_only=True)
    description: str | None = None
    hidden: bool = False
    geometry: str | None = None
    transform: Transform | None = None
    fill: Fill | None = None
    line: Line | None = None
    children: tuple["DrawingShape", ...] = field(default=())

    def walk(self) -> Iterator["DrawingShape"]:
        """Iterates over this shape and every shape inside it.

        Yields:
            This shape first, then its descendants, depth first.
        """
        yield self
        for child in self.children:
            yield from child.walk()
