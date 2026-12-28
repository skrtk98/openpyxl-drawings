"""openpyxl with read access to shapes and pictures on worksheets.

Reads shapes, text boxes, connectors, groups and pictures drawn on
worksheets, without Pillow. ``load_workbook`` works like
``openpyxl.load_workbook`` and gives every worksheet ``drawings`` /
``iter_drawings()`` / ``get_drawing(name)`` for shapes and ``images`` /
``iter_images()`` / ``get_image(name)`` for pictures.

Typical usage example:

    from openpyxl_drawings import load_workbook

    wb = load_workbook("book.xlsx")
    ws = wb["Sheet1"]
    for shape in ws.iter_drawings():
        print(shape.name, shape.anchor.start.coordinate, shape.text)
    for image in ws.images:
        image.save(f"{image.name}.{image.format}")
"""

from importlib.metadata import PackageNotFoundError, version

from ._common import Anchor, CellMarker, Point, Size, Transform
from .images import Crop, ImagePart, SheetImage
from .reader import DrawingExcelReader, load_workbook
from .shapes import Color, DrawingShape, Fill, Line
from .workbook import DrawingWorkbook, DrawingWorksheet

try:
    __version__ = version("openpyxl-drawings")
except PackageNotFoundError:  # pragma: no cover - running from a source tree
    __version__ = "unknown"

__all__ = [
    "Anchor",
    "CellMarker",
    "Color",
    "Crop",
    "DrawingExcelReader",
    "DrawingShape",
    "DrawingWorkbook",
    "DrawingWorksheet",
    "Fill",
    "ImagePart",
    "Line",
    "Point",
    "SheetImage",
    "Size",
    "Transform",
    "load_workbook",
]
