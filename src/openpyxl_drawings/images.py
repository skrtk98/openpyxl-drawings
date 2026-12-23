"""Read-only data model for pictures on a worksheet.

All lengths are in EMU (English Metric Units; 914400 EMU = 1 inch).
"""

import posixpath
from dataclasses import dataclass
from os import PathLike
from pathlib import Path

from ._common import Anchor, Transform

# file extension -> normalised format name
_FORMATS = {
    "jpg": "jpeg",
    "jpe": "jpeg",
    "jfif": "jpeg",
    "tif": "tiff",
}


@dataclass(frozen=True, slots=True)
class Crop:
    """The source rectangle (``a:srcRect``) of a cropped picture.

    Each value is how much is cut from that edge, in 1/1000 of a percent
    (``25000`` means 25 %). Negative values extend the picture.

    Attributes:
        left: Cut from the left edge.
        top: Cut from the top edge.
        right: Cut from the right edge.
        bottom: Cut from the bottom edge.
    """

    left: int = 0
    top: int = 0
    right: int = 0
    bottom: int = 0


@dataclass(frozen=True, slots=True, eq=False)
class ImagePart:
    """An image file stored in the package, e.g. ``xl/media/image1.png``.

    Pictures that show the same file share one ``ImagePart``.

    Attributes:
        path: Path inside the .xlsx archive.
        content_type: MIME type from ``[Content_Types].xml``, or ``None`` if
            the package does not declare one.
        data: The file contents, unchanged.
    """

    path: str
    content_type: str | None
    data: bytes

    @property
    def filename(self) -> str:
        """str: The file name of ``path``, e.g. ``"image1.png"``."""
        return posixpath.basename(self.path)

    @property
    def extension(self) -> str:
        """str: Lower-case file extension without the dot, e.g. ``"png"``."""
        return posixpath.splitext(self.path)[1].lstrip(".").lower()

    @property
    def format(self) -> str:
        """str: Image format taken from the extension, e.g. ``"png"`` or ``"emf"``.

        ``jpg`` and similar are normalised to ``"jpeg"``, ``tif`` to ``"tiff"``.
        """
        return _FORMATS.get(self.extension, self.extension)

    def save(self, path: str | PathLike[str]) -> Path:
        """Write the image bytes unchanged to a file.

        Args:
            path: Destination file. It is overwritten if it exists.

        Returns:
            The destination as a ``Path``.
        """
        path = Path(path)
        path.write_bytes(self.data)
        return path

    def __repr__(self) -> str:
        """Show the path, content type and size instead of the raw bytes."""
        return f"ImagePart({self.path!r}, {self.content_type!r}, {len(self.data)} bytes)"


@dataclass(frozen=True, slots=True)
class SheetImage:
    """A picture (``xdr:pic``) drawn on a worksheet, possibly inside a group.

    Attributes:
        id: The drawing object id (``cNvPr/@id``).
        name: The name shown in Excel's selection pane, e.g. ``"Picture 1"``.
        anchor: The anchor of the top-level element. Pictures in a group share
            their group's anchor.
        part: The embedded image, or ``None`` if the picture is only linked or
            its file is missing from the package.
        svg_part: The SVG original, when ``part`` is the PNG fallback Excel
            stores for SVG images.
        link: Target of a linked (not embedded) picture, e.g. a file path or URL.
        description: Alt text (``descr``).
        title: Alt text title.
        hidden: Whether the picture is hidden.
        transform: The picture's own transform, if it has one.
        crop: The crop applied to the image, if any.
        group: Name of the innermost group containing the picture, or ``None``
            for a top-level picture.
    """

    id: int | None
    name: str
    anchor: Anchor
    part: ImagePart | None
    svg_part: ImagePart | None = None
    link: str | None = None
    description: str | None = None
    title: str | None = None
    hidden: bool = False
    transform: Transform | None = None
    crop: Crop | None = None
    group: str | None = None

    @property
    def data(self) -> bytes | None:
        """bytes | None: The embedded image bytes, or ``None`` if there is no ``part``."""
        return None if self.part is None else self.part.data

    @property
    def format(self) -> str | None:
        """str | None: The embedded image format, or ``None`` if there is no ``part``."""
        return None if self.part is None else self.part.format

    def save(self, path: str | PathLike[str]) -> Path:
        """Write the embedded image bytes unchanged to a file.

        Args:
            path: Destination file. It is overwritten if it exists.

        Returns:
            The destination as a ``Path``.

        Raises:
            ValueError: If the picture has no embedded image.
        """
        if self.part is None:
            raise ValueError(f"Picture {self.name!r} has no embedded image")
        return self.part.save(path)
