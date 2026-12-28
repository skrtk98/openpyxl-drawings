import openpyxl
import pytest

from openpyxl_drawings import (
    Anchor,
    CellMarker,
    Color,
    DrawingShape,
    DrawingWorkbook,
    DrawingWorksheet,
    Fill,
    Line,
    Point,
    Size,
    load_workbook,
)

from .conftest import DRAWING_HEAD, build_workbook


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
        "TextBox 1",
        "Group 1",
        "Inner Shape",
        "Connector 1",
        "Plain",
    ]


def test_text_box(ws):
    box = ws.get_drawing("TextBox 1")
    assert box.id == 2
    assert box.kind == "text_box"
    assert box.description == "note"
    assert box.text == "Hello\nWorld\n42二行目\na < b & c x"  # a:br and a:fld are kept
    assert box.html == (
        '<p><span style="font-size: 18pt; font-weight: bold; font-style: italic; '
        "text-decoration: underline line-through; color: #FF0000; font-family: &#x27;Arial&#x27;; "
        'vertical-align: super">Hello</span><br>World</p>'
        '<p><span style="font-size: 9pt">42</span>二行目</p>'
        '<p style="text-align: center; white-space: pre-wrap">'
        '<span style="font-size: 12pt; font-weight: bold">a &lt; b &amp; c</span>'
        '<span style="font-size: 12pt; font-weight: normal; color: #00FF00"> x</span>'
        "</p>"
    )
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
    assert group.text is None and group.html is None
    assert group.anchor.kind == "oneCell"
    assert group.anchor.start.coordinate == "G1"
    assert group.anchor.size == Size(500, 600)
    assert group.transform.child_offset == Point(1, 2)
    assert group.transform.child_size == Size(3, 4)
    assert [c.name for c in group.children] == ["Inner Shape", "Connector 1"]

    inner, connector = group.children
    assert inner.kind == "shape" and inner.hidden
    assert inner.text == "inside" and inner.html == "<p>inside</p>"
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
    assert (plain.text, plain.html, plain.transform, plain.fill, plain.line) == (None, None, None, None, None)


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
    with pytest.raises(ValueError, match="read_only"):
        load_workbook(sample_xlsx, read_only=True)


FALLBACK_DRAWING = (
    DRAWING_HEAD
    + """
<mc:AlternateContent>
  <mc:Fallback>
    <xdr:oneCellAnchor>
      <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
      <xdr:ext cx="10" cy="20"/>
      <xdr:sp>
        <xdr:nvSpPr><xdr:cNvPr id="2" name="Fallback Box"/><xdr:cNvSpPr/></xdr:nvSpPr>
        <xdr:spPr/>
        <xdr:txBody><a:bodyPr/><a:p><a:r><a:t>from fallback</a:t></a:r></a:p></xdr:txBody>
      </xdr:sp>
      <xdr:clientData/>
    </xdr:oneCellAnchor>
  </mc:Fallback>
</mc:AlternateContent>
<xdr:absoluteAnchor>
  <xdr:pos x="1" y="2"/><xdr:ext cx="3" cy="4"/>
  <mc:AlternateContent>
    <mc:Fallback>
      <xdr:sp>
        <xdr:nvSpPr><xdr:cNvPr id="3" name="Inner Fallback"/><xdr:cNvSpPr/></xdr:nvSpPr>
        <xdr:spPr/>
      </xdr:sp>
    </mc:Fallback>
  </mc:AlternateContent>
  <xdr:clientData/>
</xdr:absoluteAnchor>
</xdr:wsDr>"""
)


def test_alternate_content_fallback_only(tmp_path):
    ws = load_workbook(build_workbook(tmp_path / "fallback.xlsx", FALLBACK_DRAWING))["Shapes"]
    assert [s.name for s in ws.iter_drawings()] == ["Fallback Box", "Inner Fallback"]
    box = ws.get_drawing("Fallback Box")
    assert box.text == "from fallback"
    assert box.anchor.kind == "oneCell"
    assert box.anchor.start.coordinate == "A1"
    assert ws.get_drawing("Inner Fallback").anchor.kind == "absolute"


HTML_EDGES_DRAWING = (
    DRAWING_HEAD
    + """
<xdr:oneCellAnchor>
  <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
  <xdr:ext cx="1" cy="1"/>
  <xdr:sp>
    <xdr:nvSpPr><xdr:cNvPr id="2" name="Edges"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>
    <xdr:spPr/>
    <xdr:txBody><a:bodyPr/>
      <a:p><a:pPr algn="r"><a:defRPr u="dbl" strike="sngStrike" baseline="-25000"><a:latin typeface="Arial Black"/><a:ea typeface="Noto Sans JP"/></a:defRPr></a:pPr><a:r><a:rPr><a:solidFill><a:sysClr val="windowText" lastClr="000000"/></a:solidFill></a:rPr><a:t>&lt;tag&gt; &amp; "quote"</a:t></a:r></a:p>
      <a:p><a:pPr algn="just"/><a:r><a:rPr u="none" strike="noStrike" b="0" i="0"/><a:t>plain</a:t></a:r><a:r><a:t/></a:r><a:br/></a:p>
      <a:p><a:r><a:rPr><a:latin typeface="Font &quot;A&quot;"/></a:rPr><a:t>quoted</a:t></a:r></a:p>
      <a:p><a:r><a:t xml:space="preserve">  two  spaces&#10;next</a:t></a:r></a:p>
      <a:p><a:r><a:rPr baseline="30%" sz="1850"><a:solidFill><a:srgbClr val="FF0000; background: red"/></a:solidFill></a:rPr><a:t>pct</a:t></a:r><a:r><a:rPr baseline="-25%" sz="bad"/><a:t>neg</a:t></a:r><a:r><a:rPr baseline="12.5%"/><a:t>frac</a:t></a:r></a:p>
      <a:p/>
    </xdr:txBody>
  </xdr:sp>
  <xdr:clientData/>
</xdr:oneCellAnchor>
</xdr:wsDr>"""
)


@pytest.mark.filterwarnings("ignore:DrawingML support is incomplete")
def test_html_edge_cases(tmp_path):
    ws = load_workbook(build_workbook(tmp_path / "html.xlsx", HTML_EDGES_DRAWING))["Shapes"]
    box = ws.get_drawing("Edges")
    assert box.text == '<tag> & "quote"\nplain\n\nquoted\n  two  spaces\nnext\npctnegfrac\n'
    assert box.html == (
        '<p style="text-align: right"><span style="text-decoration: underline line-through double; '
        "color: #000000; font-family: &#x27;Arial Black&#x27;, &#x27;Noto Sans JP&#x27;; vertical-align: sub"
        '">&lt;tag&gt; &amp; &quot;quote&quot;</span></p>'
        '<p style="text-align: justify"><span style="font-weight: normal; font-style: normal">plain</span><br></p>'
        '<p><span style="font-family: &#x27;Font &quot;A&quot;&#x27;">quoted</span></p>'
        '<p style="white-space: pre-wrap">  two  spaces\nnext</p>'
        '<p><span style="font-size: 18.5pt; vertical-align: super">pct</span>'
        '<span style="vertical-align: sub">neg</span>'
        '<span style="vertical-align: super">frac</span></p>'
        "<p><br></p>"
    )


_INFINITE_PCT = "9" * 400 + "%"
_OVERFLOW_PCT = "9" * 306 + "%"
_NEG_OVERFLOW_PCT = "-" + "9" * 306 + "%"
_HUGE_SIZE = "9" * 400

HTML_OVERRIDES_DRAWING = (
    DRAWING_HEAD
    + f"""
<xdr:oneCellAnchor>
  <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
  <xdr:ext cx="1" cy="1"/>
  <xdr:sp>
    <xdr:nvSpPr><xdr:cNvPr id="2" name="Overrides"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>
    <xdr:spPr/>
    <xdr:txBody><a:bodyPr/>
      <a:p><a:pPr><a:defRPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Arial"/><a:ea typeface="Noto Sans JP"/></a:defRPr></a:pPr><a:r><a:rPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:latin typeface="Times New Roman"/></a:rPr><a:t>theme color</a:t></a:r><a:r><a:t>inherits</a:t></a:r></a:p>
      <a:p><a:pPr><a:defRPr><a:latin typeface="Arial"/></a:defRPr></a:pPr><a:r><a:rPr><a:latin typeface="+mn-lt"/></a:rPr><a:t>theme font</a:t></a:r></a:p>
      <a:p><a:pPr><a:defRPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:defRPr></a:pPr><a:r><a:rPr><a:noFill/></a:rPr><a:t>nofill</a:t></a:r><a:r><a:rPr><a:gradFill/></a:rPr><a:t>grad</a:t></a:r><a:r><a:t>inherited</a:t></a:r></a:p>
      <a:p><a:r><a:rPr><a:latin typeface="DIN 1451"/><a:ea typeface="inherit"/></a:rPr><a:t>keywords</a:t></a:r><a:r><a:rPr baseline="{_INFINITE_PCT}"/><a:t>huge</a:t></a:r><a:r><a:rPr baseline="{_OVERFLOW_PCT}"/><a:t>overflow</a:t></a:r><a:r><a:rPr baseline="{_NEG_OVERFLOW_PCT}"/><a:t>negative</a:t></a:r></a:p>
      <a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:solidFill></a:rPr><a:t>alpha</a:t></a:r><a:r><a:rPr sz="{_HUGE_SIZE}"/><a:t>bigsize</a:t></a:r></a:p>
    </xdr:txBody>
  </xdr:sp>
  <xdr:clientData/>
</xdr:oneCellAnchor>
</xdr:wsDr>"""
)


@pytest.mark.filterwarnings("ignore:DrawingML support is incomplete")
def test_html_overrides_and_unresolved_values(tmp_path):
    ws = load_workbook(build_workbook(tmp_path / "overrides.xlsx", HTML_OVERRIDES_DRAWING))["Shapes"]
    box = ws.get_drawing("Overrides")
    assert box.html == (
        "<p>"
        '<span style="font-family: &#x27;Times New Roman&#x27;, &#x27;Noto Sans JP&#x27;">theme color</span>'
        '<span style="color: #FF0000; font-family: &#x27;Arial&#x27;, &#x27;Noto Sans JP&#x27;">inherits</span>'
        "</p>"
        "<p>theme font</p>"
        '<p>nofillgrad<span style="color: #FF0000">inherited</span></p>'
        "<p>"
        '<span style="font-family: &#x27;DIN 1451&#x27;, &#x27;inherit&#x27;">keywords</span>'
        "hugeoverflownegative</p>"
        "<p>alphabigsize</p>"
    )


def test_positional_construction_kept():
    anchor = Anchor(kind="absolute")
    shape = DrawingShape(1, "box", "shape", anchor, "text", "alt", True)
    assert shape.text == "text"
    assert shape.description == "alt"
    assert shape.hidden is True
    assert shape.html is None
