import openpyxl
import pytest

from openpyxl_drawings import (
    CellMarker,
    Crop,
    DrawingWorkbook,
    DrawingWorksheet,
    Point,
    Size,
    load_workbook,
)

from .conftest import EMF, JPEG, PNG, SVG


@pytest.fixture
def wb(sample_xlsx):
    return load_workbook(sample_xlsx)


@pytest.fixture
def ws(wb):
    return wb["Pictures"]


def test_types(wb):
    assert isinstance(wb, DrawingWorkbook)
    assert isinstance(wb, openpyxl.Workbook)
    assert all(isinstance(ws, DrawingWorksheet) for ws in wb.worksheets)
    assert wb["Pictures"]["A1"].value == "value"


def test_all_pictures_in_document_order(ws):
    # groups (nested too) and AlternateContent are searched; shapes are skipped
    assert [i.name for i in ws.images] == ["Picture 1", "Photo", "Vector", "Svg", "Linked", "Broken"]
    assert list(ws.iter_images()) == list(ws.images)


def test_two_cell_picture(ws):
    image = ws.get_image("Picture 1")
    assert image.id == 2
    assert (image.description, image.title, image.hidden) == ("logo", "Logo", False)
    assert image.data == PNG
    assert image.format == "png"
    assert image.part.path == "xl/media/image1.png"
    assert image.part.filename == "image1.png"
    assert image.part.content_type == "image/png"
    assert image.anchor.kind == "twoCell"
    assert image.anchor.edit_as == "oneCell"
    assert image.anchor.start == CellMarker(row=3, column=2, row_offset=2000, column_offset=1000)
    assert image.anchor.start.coordinate == "B3"
    assert image.anchor.end.coordinate == "E10"
    assert image.transform.offset == Point(10, 20)
    assert image.transform.size == Size(300, 400)
    assert image.transform.rotation == 90
    assert image.transform.flip_vertical and not image.transform.flip_horizontal
    assert image.crop == Crop(1000, 2000, 3000, 4000)
    assert image.group is None


def test_pictures_in_groups(ws):
    photo, vector = ws.get_image("Photo"), ws.get_image("Vector")
    assert photo.hidden
    assert photo.group == "Group 1"
    assert vector.group == "Group 2"
    assert photo.anchor is vector.anchor
    assert photo.anchor.kind == "oneCell"
    assert photo.anchor.start.coordinate == "G1"
    assert photo.anchor.size == Size(500, 600)
    # content type from an Override, format normalised from .JPG
    assert (photo.data, photo.format, photo.part.content_type) == (JPEG, "jpeg", "image/jpeg")
    assert (vector.data, vector.format, vector.part.content_type) == (EMF, "emf", "image/x-emf")
    assert vector.transform is None and vector.crop is None


def test_svg_with_png_fallback(ws):
    image = ws.get_image("Svg")
    assert image.anchor.kind == "absolute"
    assert image.anchor.position == Point(100, 200)
    assert image.anchor.start is None
    assert image.format == "png"
    assert image.svg_part.data == SVG
    assert image.svg_part.format == "svg"
    # the fallback is the same file as Picture 1, read once
    assert image.part is ws.get_image("Picture 1").part


def test_linked_and_missing(ws, tmp_path):
    linked = ws.get_image("Linked")
    assert linked.link == "file:///C:/pictures/linked.png"
    assert linked.part is None and linked.data is None and linked.format is None
    with pytest.raises(ValueError):
        linked.save(tmp_path / "x.png")
    broken = ws.get_image("Broken")
    assert broken.part is None and broken.link is None


def test_part_shared_across_sheets(wb):
    same = wb["Copy"].get_image("Same")
    assert same.anchor.start.coordinate == "C4"
    assert same.part is wb["Pictures"].get_image("Picture 1").part


def test_save(ws, tmp_path):
    path = ws.get_image("Photo").save(tmp_path / "photo.jpg")
    assert path.read_bytes() == JPEG


def test_get_image_missing(ws):
    with pytest.raises(KeyError):
        ws.get_image("nope")


def test_sheet_without_drawing(wb):
    assert wb["Empty"].images == ()


def test_new_and_copied_sheets(wb, tmp_path):
    new = wb.create_sheet("New")
    copy = wb.copy_worksheet(wb["Pictures"])
    assert isinstance(new, DrawingWorksheet) and new.images == ()
    assert isinstance(copy, DrawingWorksheet)
    wb.save(tmp_path / "out.xlsx")
    assert "New" in openpyxl.load_workbook(tmp_path / "out.xlsx").sheetnames


def test_read_only_rejected(sample_xlsx):
    with pytest.raises(ValueError, match="read_only"):
        load_workbook(sample_xlsx, read_only=True)
