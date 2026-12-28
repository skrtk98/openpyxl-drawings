"""Load a workbook together with the shapes and pictures on its worksheets."""

from collections.abc import Callable
from os import PathLike
from typing import IO, Literal, cast

from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
from openpyxl.packaging.relationship import get_dependents, get_rels_path
from openpyxl.reader.excel import KEEP_VBA, ExcelReader
from openpyxl.xml.constants import IMAGE_NS
from openpyxl.xml.functions import fromstring

from ._images_parser import parse_images
from ._shapes_parser import parse_shapes
from .images import ImagePart, SheetImage
from .shapes import DrawingShape
from .workbook import DrawingWorkbook, DrawingWorksheet


class DrawingExcelReader(ExcelReader):
    """An ExcelReader that builds a DrawingWorkbook and reads each sheet's shapes and pictures."""

    def read_workbook(self) -> None:
        """Reads the workbook part and makes the workbook a DrawingWorkbook."""
        super().read_workbook()
        # The parser creates a plain Workbook; DrawingWorkbook adds no state,
        # so switching the class makes create_sheet produce DrawingWorksheet.
        self.wb.__class__ = DrawingWorkbook

    def read_worksheets(self) -> None:
        """Reads the worksheets, then the shapes and pictures of each one."""
        super().read_worksheets()
        names = set(self.archive.namelist())
        parts: dict[str, ImagePart | None] = {}  # shared across sheets
        for ws in self.wb.worksheets:  # excludes chartsheets
            if not isinstance(ws, DrawingWorksheet):
                continue
            shapes: list[DrawingShape] = []
            images: list[SheetImage] = []
            for rel in ws._rels.find(SpreadsheetDrawing._rel_type):
                root = fromstring(self.archive.read(rel.target))
                shapes.extend(parse_shapes(root))
                images.extend(parse_images(root, self._resolver(rel.target, names, parts)))
            ws._drawing_shapes = tuple(shapes)
            ws._sheet_images = tuple(images)

    def _resolver(
        self, path: str, names: set[str], parts: dict[str, ImagePart | None]
    ) -> Callable[[str | None], tuple[ImagePart | None, str | None]]:
        """Builds the relationship resolver of one drawing part.

        Args:
            path: Archive path of the drawing, e.g. ``xl/drawings/drawing1.xml``.
            names: Every path in the archive.
            parts: Cache of image parts by archive path, shared across drawings
                so that each file is read once. Updated in place.

        Returns:
            A function mapping a relationship id to
            ``(image part, external link target)``.
        """
        rels_path = get_rels_path(path)
        rels = get_dependents(self.archive, rels_path) if rels_path in names else []
        by_id = {rel.Id: rel for rel in rels}

        def resolve(rel_id: str | None) -> tuple[ImagePart | None, str | None]:
            """Maps a relationship id to ``(image part, external link target)``."""
            rel = by_id.get(rel_id)
            if rel is None:
                return None, None
            if rel.TargetMode == "External":
                return None, cast(str, rel.Target)
            if rel.Type != IMAGE_NS:
                return None, None
            target = cast(str, rel.target)
            if target not in parts:
                parts[target] = (
                    ImagePart(target, self._content_type(target), self.archive.read(target))
                    if target in names
                    else None
                )
            return parts[target], None

        return resolve

    def _content_type(self, path: str) -> str | None:
        """Look up a part's content type: its Override, else its extension's Default."""
        for override in self.package.Override:
            if override.PartName.lstrip("/") == path:
                return cast(str, override.ContentType)
        extension = path.rsplit(".", 1)[-1].lower()
        for default in self.package.Default:
            if default.Extension.lower() == extension:
                return cast(str, default.ContentType)
        return None


def load_workbook(
    filename: str | PathLike[str] | IO[bytes],
    read_only: Literal[False] = False,
    keep_vba: bool = KEEP_VBA,
    data_only: bool = False,
    keep_links: bool = True,
    rich_text: bool = False,
) -> DrawingWorkbook:
    """Opens a workbook like ``openpyxl.load_workbook``, with shapes and pictures.

    Every worksheet of the result is a ``DrawingWorksheet``, so its shapes
    are available as ``ws.drawings`` and its pictures as ``ws.images``.
    openpyxl does not write shapes back, so saving the workbook drops them.

    Args:
        filename: A path, or a file-like object open in binary mode.
        read_only: Present only for drop-in compatibility with
            ``openpyxl.load_workbook``. Only ``False`` is accepted;
            ``True`` raises ``ValueError`` because read-only mode is not
            supported.
        keep_vba: Whether to keep VBA content.
        data_only: Whether to read cached values instead of formulas.
        keep_links: Whether to keep links to external workbooks.
        rich_text: Whether to keep rich text formatting in cells.

    Returns:
        The loaded workbook.

    Raises:
        ValueError: If ``read_only`` is ``True``, or the workbook contains
            invalid XML.
    """
    if read_only:
        raise ValueError("openpyxl_drawings does not support read_only=True")
    reader = DrawingExcelReader(
        filename,
        read_only=False,
        keep_vba=keep_vba,
        data_only=data_only,
        keep_links=keep_links,
        rich_text=rich_text,
    )
    reader.read()
    return cast(DrawingWorkbook, reader.wb)
