import openpyxl
import pytest

from openpyxl_drawings import (
    CellMarker,
    Color,
    DrawingWorkbook,
    DrawingWorksheet,
    Fill,
    Line,
    Point,
    Size,
    load_workbook,
)


@pytest.fixture
def ws(sample_xlsx):
    return load_workbook(sample_xlsx)["Shapes"]


def test_types(sample_xlsx):
    wb = load_workbook(sample_xlsx)
    assert isinstance(wb, DrawingWorkbook)
    assert isinstance(wb, openpyxl.Workbook)
    assert all(isinstance(ws, DrawingWorksheet) for ws in wb.worksheets)
    assert wb.sheetnames == ["Shapes", "Empty", "Chart"]
    assert wb["Shapes"]["A3"].value == 2


def test_top_level_and_all(ws):
    assert [s.name for s in ws.drawings] == ["TextBox 1", "Group 1", "Plain"]
    assert [s.name for s in ws.iter_drawings()] == [
        "TextBox 1", "Group 1", "Inner Shape", "Connector 1", "Plain",
    ]


def test_text_box(ws):
    box = ws.get_drawing("TextBox 1")
    assert box.id == 2
    assert box.kind == "text_box"
    assert box.description == "note"
    assert box.text == "Hello\nWorld\n42二行目"  # a:br and a:fld are kept
    assert box.geometry == "rect"
    assert box.anchor.kind == "twoCell"
    assert box.anchor.edit_as == "oneCell"
    assert box.anchor.start == CellMarker(row=2, column=2, row_offset=2000, column_offset=1000)
    assert box.anchor.start.coordinate == "B2"
    assert box.anchor.end.coordinate == "E6"
    assert box.transform.offset == Point(10, 20)
    assert box.transform.size == Size(300, 400)
    assert box.transform.rotation == 90
    assert box.transform.flip_horizontal and not box.transform.flip_vertical
    assert box.fill == Fill("solidFill", Color("schemeClr", "accent1", (("lumMod", "75000"),)))
    assert box.line == Line(12700, "dash", Fill("solidFill", Color("srgbClr", "FF0000")))


def test_group_inside_alternate_content(ws):
    group = ws.get_drawing("Group 1")
    assert group.kind == "group"
    assert group.text is None
    assert group.anchor.kind == "oneCell"
    assert group.anchor.start.coordinate == "G1"
    assert group.anchor.size == Size(500, 600)
    assert group.transform.child_offset == Point(1, 2)
    assert group.transform.child_size == Size(3, 4)
    assert [c.name for c in group.children] == ["Inner Shape", "Connector 1"]

    inner, connector = group.children
    assert inner.kind == "shape" and inner.hidden
    assert inner.text == "inside"
    assert inner.geometry == "custom"
    assert inner.fill == Fill("noFill")
    assert inner.anchor is group.anchor
    assert connector.kind == "connector"
    assert connector.geometry == "line"
    assert connector.text is None


def test_absolute_anchor_without_properties(ws):
    plain = ws.get_drawing("Plain")
    assert plain.anchor.kind == "absolute"
    assert plain.anchor.position == Point(100, 200)
    assert plain.anchor.size == Size(700, 800)
    assert plain.anchor.start is None
    assert (plain.text, plain.transform, plain.fill, plain.line) == (None, None, None, None)


def test_get_drawing_missing(ws):
    with pytest.raises(KeyError):
        ws.get_drawing("nope")


def test_sheet_without_drawing(sample_xlsx):
    wb = load_workbook(sample_xlsx)
    assert wb["Empty"].drawings == ()
    assert list(wb["Empty"].iter_drawings()) == []


def test_chart_still_loaded_by_openpyxl(sample_xlsx):
    wb = load_workbook(sample_xlsx)
    assert len(wb["Chart"]._charts) == 1


def test_new_and_copied_sheets(sample_xlsx, tmp_path):
    wb = load_workbook(sample_xlsx)
    new = wb.create_sheet("New")
    copy = wb.copy_worksheet(wb["Shapes"])
    assert isinstance(new, DrawingWorksheet) and new.drawings == ()
    assert isinstance(copy, DrawingWorksheet)
    wb.save(tmp_path / "out.xlsx")
    reloaded = openpyxl.load_workbook(tmp_path / "out.xlsx")
    assert "New" in reloaded.sheetnames


def test_read_only_rejected(sample_xlsx):
    with pytest.raises(ValueError):
        load_workbook(sample_xlsx, read_only=True)
