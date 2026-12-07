import io

import pytest
from openpyxl import load_workbook

from html_sheets import HtmlToExcel, convert_value, html_to_excel, parse_tables, read_tables
from html_sheets.cli import main

SIMPLE = """
<table id="people">
  <caption>Staff list</caption>
  <thead><tr><th>Name</th><th>Age</th><th>Salary</th></tr></thead>
  <tbody>
    <tr><td>Asha</td><td>31</td><td>1,200.50</td></tr>
    <tr><td>Ravi</td><td>045</td><td>12%</td></tr>
  </tbody>
</table>
"""


def wb_from(html, **opts):
    buf = io.BytesIO()
    html_to_excel(html, buf, **opts)
    buf.seek(0)
    return load_workbook(buf)


def test_parse_basic():
    (t,) = parse_tables(SIMPLE)
    assert t.caption == "Staff list"
    assert t.id == "people"
    assert t.header_rows == 1
    assert t.text_rows()[0] == ["Name", "Age", "Salary"]
    assert t.n_cols == 3


def test_values_and_sheet_name():
    wb = wb_from(SIMPLE)
    ws = wb["Staff list"]
    assert [c.value for c in ws[1]] == ["Name", "Age", "Salary"]
    assert ws["B2"].value == 31
    assert ws["C2"].value == 1200.5 and ws["C2"].number_format == "#,##0.00"
    assert ws["B3"].value == "045"          # leading zero kept as text
    assert ws["C3"].value == pytest.approx(0.12) and ws["C3"].number_format == "0%"
    assert ws["A1"].font.bold
    assert ws.freeze_panes == "A2"


def test_no_number_conversion():
    ws = wb_from(SIMPLE, convert_numbers=False).active
    assert ws["B2"].value == "31"


@pytest.mark.parametrize("text,expected", [
    ("42", 42), ("-3.5", -3.5), ("1,000", 1000), ("abc", "abc"),
    ("0", 0), ("0.5", 0.5), ("00123", "00123"), ("1234567890123456", "1234567890123456"),
    ("1,23", "1,23"), ("", ""),
])
def test_convert_value(text, expected):
    assert convert_value(text)[0] == expected


def test_colspan_rowspan_merges():
    html = """<table>
      <tr><th colspan="2">Region</th><th rowspan="2">Total</th></tr>
      <tr><th>North</th><th>South</th></tr>
      <tr><td>1</td><td>2</td><td>3</td></tr>
    </table>"""
    ws = wb_from(html).active
    merged = {str(r) for r in ws.merged_cells.ranges}
    assert merged == {"A1:B1", "C1:C2"}
    assert ws["A2"].value == "North" and ws["B2"].value == "South"
    assert [c.value for c in ws[3]] == [1, 2, 3]
    assert ws.freeze_panes == "A3"


def test_rowspan_pushes_later_cells_right():
    html = """<table>
      <tr><td rowspan="2">A</td><td>B</td></tr>
      <tr><td>C</td></tr>
    </table>"""
    ws = wb_from(html).active
    assert ws["B2"].value == "C"


def test_multiple_tables_and_selection():
    html = "<table><tr><td>first</td></tr></table><table><tr><td>second</td></tr></table>"
    wb = wb_from(html)
    assert wb.sheetnames == ["Table 1", "Table 2"]
    assert wb_from(html, tables=1).active["A1"].value == "second"
    assert wb_from(html, match="SECOND").active["A1"].value == "second"
    assert wb_from(html, sheet_names=["X", "Y"]).sheetnames == ["X", "Y"]


def test_single_sheet():
    html = "<table><tr><td>a</td></tr></table><table><tr><td>b</td></tr></table>"
    ws = wb_from(html, single_sheet=True, gap_rows=1).active
    assert ws["A1"].value == "a" and ws["A3"].value == "b"


def test_messy_html():
    html = """<TABLE><TR><TD>a &amp; b<TD>x<br>y
              <TR><TD>  lots   of
              space </TD><td><p>p1</p><p>p2</p></td>
              <script>bad()</script></TABLE>"""
    (t,) = parse_tables(html)
    assert t.text_rows() == [["a & b", "x\ny"], ["lots of space", "p1\np2"]]


def test_nested_tables_are_separate():
    html = "<table><tr><td>outer<table><tr><td>inner</td></tr></table></td></tr></table>"
    outer, inner = parse_tables(html)
    assert outer.text_rows() == [["outer"]]
    assert inner.text_rows() == [["inner"]]


def test_hyperlink_and_caption():
    html = '<table><caption>Links</caption><tr><td><a href="https://example.com">site</a></td></tr></table>'
    ws = wb_from(html, include_caption=True).active
    assert ws["A1"].value == "Links"
    assert ws["A2"].hyperlink.target == "https://example.com"


def test_duplicate_and_invalid_sheet_names():
    html = "<table><caption>a/b</caption><tr><td>1</td></tr></table>" * 2
    assert wb_from(html).sheetnames == ["a b", "a b (2)"]


def test_no_tables_raises():
    with pytest.raises(ValueError):
        html_to_excel("<p>nothing</p>", io.BytesIO())


def test_file_and_cli(tmp_path):
    src = tmp_path / "page.html"
    src.write_text(SIMPLE, encoding="utf-8")
    assert len(read_tables(src)) == 1
    assert main([str(src)]) == 0
    assert (tmp_path / "page.xlsx").exists()
    out = tmp_path / "custom.xlsx"
    assert main([str(src), "-o", str(out), "--single-sheet", "--caption"]) == 0
    assert load_workbook(out).active["A1"].value == "Staff list"


def test_to_bytes():
    data = HtmlToExcel().to_bytes(SIMPLE)
    assert data[:2] == b"PK"  # xlsx is a zip file


def test_parse_color_formats():
    from html_sheets.styles import parse_color, style_colors

    assert parse_color("#f00") == "FF0000"
    assert parse_color("#00ff0080") == "7FFF7F"  # 50% alpha blended onto white
    assert parse_color("rgb(0, 128, 255)") == "0080FF"
    assert parse_color("rgb(0 0 0 / 50%)") == "808080"
    assert parse_color("LightBlue") == "ADD8E6"
    assert parse_color("transparent") is None
    assert parse_color("nonsense") is None
    assert style_colors("background: url(x.png) no-repeat #123456; color: red !important") == (
        "123456",
        "FF0000",
    )
    assert style_colors("background-color: yellow; background: blue") == ("FFFF00", None)


COLORED = """
<table style="color: navy">
  <thead style="background-color: #ccc">
    <tr><th>Name</th><th style="background:#ffeb9c; color:#9c5700">Score</th></tr>
  </thead>
  <tbody>
    <tr style="background-color: lightyellow"><td>Asha</td><td style="color: red">5</td></tr>
    <tr><td><a href="https://example.com">Ravi</a></td><td>7</td></tr>
  </tbody>
</table>
"""


def test_colors_inherited_from_inline_styles():
    (t,) = parse_tables(COLORED)
    head, row1, row2 = t.rows
    assert (head[0].bg_color, head[0].color) == ("CCCCCC", "000080")
    assert (head[1].bg_color, head[1].color) == ("FFEB9C", "9C5700")
    assert (row1[0].bg_color, row1[0].color) == ("FFFFE0", "000080")
    assert (row1[1].bg_color, row1[1].color) == ("FFFFE0", "FF0000")
    assert (row2[0].bg_color, row2[0].color) == (None, "000080")  # thead colour doesn't leak


def test_colors_written_and_no_default_colors():
    ws = wb_from(COLORED).active
    assert ws["A1"].fill.fgColor.rgb == "00CCCCCC"
    assert ws["A1"].font.bold and ws["A1"].font.color.rgb == "00000080"
    assert ws["B2"].font.color.rgb == "00FF0000"
    assert ws["A3"].fill.fill_type is None
    assert ws["A3"].font.underline == "single" and ws["A3"].font.color.rgb == "00000080"

    plain = wb_from(SIMPLE).active  # no inline styles -> no fills or font colours
    for row in plain.iter_rows():
        for c in row:
            assert c.fill.fill_type is None
            assert c.font.color is None or c.font.color.type == "theme"  # default text

    off = wb_from(COLORED, colors=False).active
    assert off["A1"].fill.fill_type is None and off["A1"].font.color is None
