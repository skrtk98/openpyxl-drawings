"""Build small .xlsx files with hand-written drawing parts.

openpyxl cannot write shapes, so a workbook is saved with openpyxl and a
drawing part is then injected into the zip archive.
"""

import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference

DRAWING_HEAD = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
    ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    ' xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">'
)

SAMPLE_DRAWING = (
    DRAWING_HEAD
    + """
<xdr:twoCellAnchor editAs="oneCell">
  <xdr:from><xdr:col>1</xdr:col><xdr:colOff>1000</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>2000</xdr:rowOff></xdr:from>
  <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
  <xdr:sp macro="" textlink="">
    <xdr:nvSpPr><xdr:cNvPr id="2" name="TextBox 1" descr="note"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>
    <xdr:spPr>
      <a:xfrm rot="5400000" flipH="1"><a:off x="10" y="20"/><a:ext cx="300" cy="400"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      <a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill>
      <a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="dash"/></a:ln>
    </xdr:spPr>
    <xdr:txBody><a:bodyPr/>
      <a:p><a:r><a:rPr sz="1800" b="1" i="1" u="sng" strike="sngStrike" baseline="30000"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Hello</a:t></a:r><a:br/><a:r><a:t>World</a:t></a:r></a:p>
      <a:p><a:fld id="{1}" type="slidenum"><a:rPr sz="900"/><a:t>42</a:t></a:fld><a:r><a:t>二行目</a:t></a:r></a:p>
      <a:p><a:pPr algn="ctr"><a:defRPr sz="1200" b="1"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:defRPr></a:pPr><a:r><a:rPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:rPr><a:t>a &lt; b &amp; c</a:t></a:r><a:r><a:rPr b="0"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:rPr><a:t> x</a:t></a:r></a:p>
    </xdr:txBody>
  </xdr:sp>
  <xdr:clientData/>
</xdr:twoCellAnchor>
<mc:AlternateContent>
  <mc:Choice Requires="a14">
    <xdr:oneCellAnchor>
      <xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
      <xdr:ext cx="500" cy="600"/>
      <xdr:grpSp>
        <xdr:nvGrpSpPr><xdr:cNvPr id="10" name="Group 1"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
        <xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="500" cy="600"/><a:chOff x="1" y="2"/><a:chExt cx="3" cy="4"/></a:xfrm></xdr:grpSpPr>
        <xdr:sp>
          <xdr:nvSpPr><xdr:cNvPr id="11" name="Inner Shape" hidden="1"/><xdr:cNvSpPr/></xdr:nvSpPr>
          <xdr:spPr><a:custGeom/><a:noFill/></xdr:spPr>
          <xdr:txBody><a:bodyPr/><a:p><a:r><a:t>inside</a:t></a:r></a:p></xdr:txBody>
        </xdr:sp>
        <xdr:cxnSp>
          <xdr:nvCxnSpPr><xdr:cNvPr id="12" name="Connector 1"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
          <xdr:spPr><a:prstGeom prst="line"><a:avLst/></a:prstGeom></xdr:spPr>
        </xdr:cxnSp>
      </xdr:grpSp>
      <xdr:clientData/>
    </xdr:oneCellAnchor>
  </mc:Choice>
  <mc:Fallback/>
</mc:AlternateContent>
<xdr:absoluteAnchor>
  <xdr:pos x="100" y="200"/><xdr:ext cx="700" cy="800"/>
  <xdr:sp>
    <xdr:nvSpPr><xdr:cNvPr id="20" name="Plain"/><xdr:cNvSpPr/></xdr:nvSpPr>
    <xdr:spPr/>
  </xdr:sp>
  <xdr:clientData/>
</xdr:absoluteAnchor>
</xdr:wsDr>"""
)

DRAWING_CT = "application/vnd.openxmlformats-officedocument.drawing+xml"
DRAWING_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"


def build_workbook(path: Path, drawing_xml: str) -> Path:
    """Sheets: "Shapes" (with drawing_xml), "Empty", and chartsheet "Chart"."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Shapes"
    for i in range(3):
        ws.append([i])
    wb.create_sheet("Empty")
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=1, min_row=1, max_row=3))
    wb.create_chartsheet("Chart").add_chart(chart)
    plain = path.with_suffix(".plain.xlsx")
    wb.save(plain)

    with zipfile.ZipFile(plain) as src, zipfile.ZipFile(path, "w") as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(
                    b"</Types>",
                    f'<Override PartName="/xl/drawings/shapes1.xml" ContentType="{DRAWING_CT}"/></Types>'.encode(),
                )
            elif item.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(
                    b"</worksheet>",
                    b'<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
                    b' r:id="rIdShapes"/></worksheet>',
                )
            dst.writestr(item, data)
        dst.writestr("xl/drawings/shapes1.xml", drawing_xml)
        dst.writestr(
            "xl/worksheets/_rels/sheet1.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rIdShapes" Type="{DRAWING_REL}" Target="../drawings/shapes1.xml"/>'
            "</Relationships>",
        )
    return path


@pytest.fixture
def sample_xlsx(tmp_path: Path) -> Path:
    return build_workbook(tmp_path / "sample.xlsx", SAMPLE_DRAWING)
