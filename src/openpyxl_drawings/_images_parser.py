"""Parse a SpreadsheetML drawing part (``xl/drawings/drawingN.xml``) into pictures."""

from collections.abc import Callable, Iterator
from typing import Any

from ._common import (
    ANCHOR_KINDS,
    TRUE,
    XDR,
    A,
    Anchor,
    R,
    _anchor,
    _children,
    _int,
    _transform,
)
from .images import Crop, ImagePart, SheetImage

ASVG = "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}"

# relationship id -> (ImagePart | None, external link target | None)
Resolver = Callable[[str | None], tuple[ImagePart | None, str | None]]


def parse_images(root: Any, resolve: Resolver) -> list[SheetImage]:
    """Parses the pictures of a drawing part.

    Args:
        root: The parsed root element of the drawing part.
        resolve: Maps a relationship id of the drawing to
            ``(image part, external link target)``.

    Returns:
        Every picture, groups included, in document order.
    """
    images: list[SheetImage] = []
    for element in _children(root):
        kind = ANCHOR_KINDS.get(element.tag)
        if kind is None:
            continue
        anchor = _anchor(element, kind)
        images.extend(_pictures(element, anchor, resolve, group=None))
    return images


def _pictures(parent: Any, anchor: Anchor, resolve: Resolver, group: str | None) -> Iterator[SheetImage]:
    """Yield the pictures under ``parent``, descending into groups."""
    for element in _children(parent):
        if element.tag == f"{XDR}pic":
            yield _picture(element, anchor, resolve, group)
        elif element.tag == f"{XDR}grpSp":
            info = element.find(f"{XDR}nvGrpSpPr/{XDR}cNvPr")
            name = info.get("name", "") if info is not None else ""
            yield from _pictures(element, anchor, resolve, group=name)


def _picture(element: Any, anchor: Anchor, resolve: Resolver, group: str | None) -> SheetImage:
    """Build a ``SheetImage`` from an ``xdr:pic`` element."""
    info = element.find(f"{XDR}nvPicPr/{XDR}cNvPr")
    meta = {} if info is None else info.attrib

    part = svg_part = link = crop = None
    blip_fill = element.find(f"{XDR}blipFill")
    if blip_fill is not None:
        blip = blip_fill.find(f"{A}blip")
        if blip is not None:
            part, _ = resolve(blip.get(f"{R}embed"))
            _, link = resolve(blip.get(f"{R}link"))
            svg = blip.find(f"{A}extLst/{A}ext/{ASVG}svgBlip")
            if svg is not None:
                svg_part, _ = resolve(svg.get(f"{R}embed"))
        if (rect := blip_fill.find(f"{A}srcRect")) is not None:
            crop = Crop(
                left=_int(rect.get("l")),
                top=_int(rect.get("t")),
                right=_int(rect.get("r")),
                bottom=_int(rect.get("b")),
            )

    return SheetImage(
        id=int(meta["id"]) if "id" in meta else None,
        name=meta.get("name", ""),
        anchor=anchor,
        part=part,
        svg_part=svg_part,
        link=link,
        description=meta.get("descr"),
        title=meta.get("title"),
        hidden=meta.get("hidden") in TRUE,
        transform=_transform(element.find(f"{XDR}spPr/{A}xfrm")),
        crop=crop,
        group=group,
    )
