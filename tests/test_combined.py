"""Shapes and pictures from one load_workbook call."""

import zipfile

import pytest
from openpyxl import Workbook

from openpyxl_drawings import load_workbook

from .images.conftest import PNG

DRAWING = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<xdr:oneCellAnchor>
  <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
  <xdr:ext cx="100" cy="100"/>
  <xdr:grpSp>
    <xdr:nvGrpSpPr><xdr:cNvPr id="2" name="Group 1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
    <xdr:grpSpPr/>
    <xdr:sp macro="" textlink="">
      <xdr:nvSpPr><xdr:cNvPr id="3" name="TextBox 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>
      <xdr:spPr/>
      <xdr:txBody><a:bodyPr/><a:p><a:r><a:t>note</a:t></a:r></a:p></xdr:txBody>
    </xdr:sp>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="4" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill>
      <xdr:spPr/>
    </xdr:pic>
  </xdr:grpSp>
  <xdr:clientData/>
</xdr:oneCellAnchor>
</xdr:wsDr>"""


@pytest.fixture
def mixed_xlsx(tmp_path):
    base = tmp_path / "base.xlsx"
    Workbook().save(base)
    out = tmp_path / "mixed.xlsx"
    with zipfile.ZipFile(base) as src, zipfile.ZipFile(out, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "[Content_Types].xml":
                data = data.replace(
                    b"</Types>",
                    b'<Default Extension="png" ContentType="image/png"/>'
                    b'<Override PartName="/xl/drawings/drawing1.xml" '
                    b'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>',
                )
            elif name == "xl/worksheets/sheet1.xml":
                data = data.replace(
                    b"</worksheet>",
                    b'<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></worksheet>',
                )
            dst.writestr(name, data)
        dst.writestr(
            "xl/worksheets/_rels/sheet1.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" '
            'Target="../drawings/drawing1.xml"/></Relationships>',
        )
        dst.writestr("xl/drawings/drawing1.xml", DRAWING)
        dst.writestr(
            "xl/drawings/_rels/drawing1.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            'Target="../media/image1.png"/></Relationships>',
        )
        dst.writestr("xl/media/image1.png", PNG)
    return out


def test_shapes_and_images_from_one_load(mixed_xlsx):
    ws = load_workbook(mixed_xlsx).active
    assert [s.name for s in ws.iter_drawings()] == ["Group 1", "TextBox 1"]
    assert ws.get_drawing("TextBox 1").text == "note"
    image = ws.get_image("Picture 1")
    assert image.data == PNG
    assert image.group == "Group 1"
    assert image.anchor == ws.get_drawing("Group 1").anchor  # pictures in a group share its anchor
    assert image.anchor.start.coordinate == "B2"
