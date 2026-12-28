"""Build small .xlsx files with hand-written drawing parts and media.

The picture parts are injected into a workbook saved by openpyxl, so the
tests need neither Pillow nor Excel.
"""

import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook

PNG = b"\x89PNG\r\n\x1a\nfake-png"
JPEG = b"\xff\xd8\xff\xe0fake-jpeg"
EMF = b"\x01\x00\x00\x00fake-emf"
SVG = b'<svg xmlns="http://www.w3.org/2000/svg"/>'

DRAWING_HEAD = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
    ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    ' xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"'
    ' xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">'
)


def pic(id, name, blip, extra="", spPr="", crop=""):
    return f"""
<xdr:pic>
  <xdr:nvPicPr><xdr:cNvPr id="{id}" name="{name}" {extra}/><xdr:cNvPicPr/></xdr:nvPicPr>
  <xdr:blipFill>{blip}{crop}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
  <xdr:spPr>{spPr}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
</xdr:pic>"""


SHEET1_DRAWING = (
    DRAWING_HEAD
    + f"""
<xdr:twoCellAnchor editAs="oneCell">
  <xdr:from><xdr:col>1</xdr:col><xdr:colOff>1000</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>2000</xdr:rowOff></xdr:from>
  <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
  {
        pic(
            2,
            "Picture 1",
            '<a:blip r:embed="rId1"/>',
            'descr="logo" title="Logo"',
            '<a:xfrm rot="5400000" flipV="1"><a:off x="10" y="20"/><a:ext cx="300" cy="400"/></a:xfrm>',
            '<a:srcRect l="1000" t="2000" r="3000" b="4000"/>',
        )
    }
  <xdr:clientData/>
</xdr:twoCellAnchor>
<xdr:twoCellAnchor>
  <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
  <xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
  <xdr:sp macro="" textlink="">
    <xdr:nvSpPr><xdr:cNvPr id="3" name="TextBox 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>
    <xdr:spPr/>
    <xdr:txBody><a:bodyPr/><a:p><a:r><a:t>not a picture</a:t></a:r></a:p></xdr:txBody>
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
        <xdr:grpSpPr/>
        {pic(11, "Photo", '<a:blip r:embed="rId2"/>', 'hidden="1"')}
        <xdr:grpSp>
          <xdr:nvGrpSpPr><xdr:cNvPr id="12" name="Group 2"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
          <xdr:grpSpPr/>
          {pic(13, "Vector", '<a:blip r:embed="rId3"/>')}
        </xdr:grpSp>
      </xdr:grpSp>
      <xdr:clientData/>
    </xdr:oneCellAnchor>
  </mc:Choice>
  <mc:Fallback/>
</mc:AlternateContent>
<xdr:absoluteAnchor>
  <xdr:pos x="100" y="200"/><xdr:ext cx="700" cy="800"/>
  {
        pic(
            20,
            "Svg",
            '<a:blip r:embed="rId1"><a:extLst><a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}"><asvg:svgBlip r:embed="rId4"/></a:ext></a:extLst></a:blip>',
        )
    }
  <xdr:clientData/>
</xdr:absoluteAnchor>
<xdr:oneCellAnchor>
  <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
  <xdr:ext cx="1" cy="1"/>
  {pic(21, "Linked", '<a:blip r:link="rId5"/>')}
  <xdr:clientData/>
</xdr:oneCellAnchor>
<xdr:oneCellAnchor>
  <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>21</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
  <xdr:ext cx="1" cy="1"/>
  {pic(22, "Broken", '<a:blip r:embed="rId6"/>')}
  <xdr:clientData/>
</xdr:oneCellAnchor>
</xdr:wsDr>"""
)

SHEET1_RELS = {
    "rId1": ("image", "../media/image1.png"),
    "rId2": ("image", "../media/photo.JPG"),
    "rId3": ("image", "../media/image3.emf"),
    "rId4": ("image", "../media/image4.svg"),
    "rId5": ("image", "file:///C:/pictures/linked.png", "External"),
    "rId6": ("image", "../media/missing.png"),
}

SHEET2_DRAWING = (
    DRAWING_HEAD
    + f"""
<xdr:oneCellAnchor>
  <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
  <xdr:ext cx="1" cy="1"/>
  {pic(2, "Same", '<a:blip r:embed="rIdA"/>')}
  <xdr:clientData/>
</xdr:oneCellAnchor>
</xdr:wsDr>"""
)

SHEET2_RELS = {"rIdA": ("image", "/xl/media/image1.png")}

MEDIA = {
    "xl/media/image1.png": PNG,
    "xl/media/photo.JPG": JPEG,
    "xl/media/image3.emf": EMF,
    "xl/media/image4.svg": SVG,
}

REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
DRAWING_CT = "application/vnd.openxmlformats-officedocument.drawing+xml"
CONTENT_TYPES = (
    '<Default Extension="png" ContentType="image/png"/>'
    '<Default Extension="emf" ContentType="image/x-emf"/>'
    '<Default Extension="svg" ContentType="image/svg+xml"/>'
    '<Override PartName="/xl/media/photo.JPG" ContentType="image/jpeg"/>'
    f'<Override PartName="/xl/drawings/drawing1.xml" ContentType="{DRAWING_CT}"/>'
    f'<Override PartName="/xl/drawings/drawing2.xml" ContentType="{DRAWING_CT}"/>'
)


def _rels(rels: dict) -> str:
    items = "".join(
        f'<Relationship Id="{rid}" Type="{REL_NS}/{kind}" Target="{target}"'
        + (f' TargetMode="{mode[0]}"' if mode else "")
        + "/>"
        for rid, (kind, target, *mode) in rels.items()
    )
    return f'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{PKG_REL_NS}">{items}</Relationships>'


def build_workbook(path: Path) -> Path:
    """Sheets: "Pictures" (drawing1), "Copy" (drawing2), "Empty"."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Pictures"
    ws["A1"] = "value"
    wb.create_sheet("Copy")
    wb.create_sheet("Empty")
    plain = path.with_suffix(".plain.xlsx")
    wb.save(plain)

    drawing_ref = lambda n: (  # noqa: E731
        f'<drawing xmlns:r="{REL_NS}" r:id="rIdDrawing{n}"/></worksheet>'.encode()
    )
    with zipfile.ZipFile(plain) as src, zipfile.ZipFile(path, "w") as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(b"</Types>", CONTENT_TYPES.encode() + b"</Types>")
            elif item.filename == "xl/worksheets/sheet1.xml":
                data = data.replace(b"</worksheet>", drawing_ref(1))
            elif item.filename == "xl/worksheets/sheet2.xml":
                data = data.replace(b"</worksheet>", drawing_ref(2))
            dst.writestr(item, data)
        for n, drawing, rels in ((1, SHEET1_DRAWING, SHEET1_RELS), (2, SHEET2_DRAWING, SHEET2_RELS)):
            dst.writestr(f"xl/drawings/drawing{n}.xml", drawing)
            dst.writestr(f"xl/drawings/_rels/drawing{n}.xml.rels", _rels(rels))
            dst.writestr(
                f"xl/worksheets/_rels/sheet{n}.xml.rels",
                _rels({f"rIdDrawing{n}": ("drawing", f"../drawings/drawing{n}.xml")}),
            )
        for name, data in MEDIA.items():
            dst.writestr(name, data)
    return path


@pytest.fixture
def sample_xlsx(tmp_path: Path) -> Path:
    return build_workbook(tmp_path / "sample.xlsx")
