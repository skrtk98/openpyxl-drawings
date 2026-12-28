"""Workbook and Worksheet subclasses that expose shapes and pictures."""

from collections.abc import Iterator
from typing import cast

from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from .images import SheetImage
from .shapes import DrawingShape


class DrawingWorksheet(Worksheet):
    """A Worksheet that also exposes the shapes and pictures drawn on it.

    Both are read once by ``load_workbook`` and are not updated when the
    sheet changes. A sheet created in code has none.
    """

    _drawing_shapes: tuple[DrawingShape, ...] = ()
    _sheet_images: tuple[SheetImage, ...] = ()

    @property
    def drawings(self) -> tuple[DrawingShape, ...]:
        """tuple[DrawingShape, ...]: Top-level shapes, in document order.

        Shapes inside a group are in the group's ``children``. Pictures are
        in ``images``.
        """
        return self._drawing_shapes

    def iter_drawings(self) -> Iterator[DrawingShape]:
        """Iterates over every shape, including those inside groups.

        Yields:
            Each shape, depth first in document order.
        """
        for shape in self._drawing_shapes:
            yield from shape.walk()

    def get_drawing(self, name: str) -> DrawingShape:
        """Gets a shape by name, searching inside groups too.

        Args:
            name: The shape name shown in Excel, e.g. ``"TextBox 1"``.

        Returns:
            The first shape with that name, in ``iter_drawings`` order.

        Raises:
            KeyError: If no shape has that name.
        """
        for shape in self.iter_drawings():
            if shape.name == name:
                return shape
        raise KeyError(f"Drawing {name!r} does not exist.")

    @property
    def images(self) -> tuple[SheetImage, ...]:
        """tuple[SheetImage, ...]: Every picture, including those inside groups, in document order."""
        return self._sheet_images

    def iter_images(self) -> Iterator[SheetImage]:
        """Iterates over the pictures.

        Yields:
            Each picture of ``images``, in document order.
        """
        return iter(self._sheet_images)

    def get_image(self, name: str) -> SheetImage:
        """Gets a picture by name, searching inside groups too.

        Args:
            name: The picture name, e.g. ``"Picture 1"``.

        Returns:
            The first picture, in document order, with this name.

        Raises:
            KeyError: If no picture has this name.
        """
        for image in self._sheet_images:
            if image.name == name:
                return image
        raise KeyError(f"Image {name!r} does not exist.")


class DrawingWorkbook(Workbook):
    """A Workbook whose worksheets are ``DrawingWorksheet``."""

    def create_sheet(self, title: str | None = None, index: int | None = None) -> Worksheet:
        """Creates a worksheet, at an optional index.

        Args:
            title: The sheet title. A default title is used if omitted.
            index: The position to insert the sheet at. Appended if omitted.

        Returns:
            The new ``DrawingWorksheet``, or openpyxl's own sheet type for a
            read-only or write-only workbook.
        """
        if self.read_only or self.write_only:
            return cast(Worksheet, super().create_sheet(title, index))
        ws = DrawingWorksheet(parent=self, title=title)
        self._add_sheet(sheet=ws, index=index)
        return ws
