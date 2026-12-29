import datetime
import io
import zipfile
from pathlib import Path

import pytest
import xlwt

from excel_reader import UnreadableFileError, read_workbook
from samples import ROWS, make_ods, make_text, make_xls, make_xlsx

FIXTURES = Path(__file__).parent / "fixtures"

HTML = """<html><body>
<table><tr><td colspan="3">Report</td></tr></table>
<table><thead><tr><th>NAME</th><th>SECRET</th><th>QTY</th></tr></thead>
<tr><td>Bolt</td><td>x</td><td>007</td></tr>
<tr><td rowspan="2">Nut<br>M4</td><td>y</td><td>1,234</td></tr>
<tr><td>z</td><td>9</td></tr></table></body></html>"""

XML_2003 = """<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
<Worksheet ss:Name="S"><Table>
<Row><Cell ss:MergeAcross="1"><Data ss:Type="String">Report</Data></Cell>
<Cell><Data ss:Type="String">end</Data></Cell></Row>
<Row ss:Index="5"><Cell><Data ss:Type="String">NAME</Data></Cell>
<Cell ss:Index="3"><Data ss:Type="String">DATE</Data></Cell></Row>
<Row><Cell><Data ss:Type="String">Bolt</Data></Cell>
<Cell ss:Index="3"><Data ss:Type="DateTime">2003-01-05T00:00:00.000</Data></Cell></Row>
</Table></Worksheet>
<Worksheet ss:Name="Other"><Table><Row><Cell><Data ss:Type="String">no</Data></Cell></Row></Table></Worksheet>
</Workbook>"""


def rows(content: bytes) -> list[list[str]]:
    return read_workbook(content).values.tolist()


@pytest.mark.parametrize(
    "content",
    [
        pytest.param(make_xls(), id="xls"),
        pytest.param(make_xlsx(), id="xlsx"),
        pytest.param(make_ods(), id="ods"),
        pytest.param(make_text(), id="comma"),
        pytest.param(make_text(sep="\t"), id="tab"),
        pytest.param(make_text(sep=";"), id="semicolon"),
        pytest.param(make_text(sep="\t").decode().encode("utf-16"), id="utf16-tab"),
    ],
)
def test_reads_each_format_from_content_alone(content):
    assert rows(content) == ROWS


def test_reads_excel_95():
    assert rows((FIXTURES / "excel95.xls").read_bytes())[2][:2] == ["foo", "bar"]


def test_reads_excel_4():
    result = rows((FIXTURES / "excel4.xls").read_bytes())
    assert result[:2] == [["ID", "TOTAL", "MAIN", "SUB"], ["A", "DOG & CAT PRODUCTS", "Dog & Cat Product", ""]]


def test_reads_xlsb():
    result = rows((FIXTURES / "base.xlsb").read_bytes())
    data_row = next(row for row in result if any(row))
    assert [value for value in data_row if value][:3] == ["String", "1", "1.1"]


def test_reads_xlsx_with_unusual_internal_layout():
    result = rows((FIXTURES / "minimal_package.xlsx").read_bytes())
    assert any("4894831" in row for row in result)


def test_xls_dates_are_readable_text():
    book = xlwt.Workbook()
    style = xlwt.easyxf(num_format_str="DD/MM/YYYY")
    book.add_sheet("S").write(0, 0, datetime.datetime(1999, 12, 31), style)
    out = io.BytesIO()
    book.save(out)
    assert rows(out.getvalue()) == [["1999-12-31 00:00:00"]]


def test_reads_html_keeping_text_exactly_as_written():
    assert rows(HTML.encode()) == [
        ["Report", "", ""],
        ["NAME", "SECRET", "QTY"],
        ["Bolt", "x", "007"],
        ["Nut M4", "y", "1,234"],
        ["", "z", "9"],
    ]


def test_html_layout_table_keeps_the_data_inside_it():
    nested = "<table><tr><td>Title<table><tr><td>NAME</td><td>QTY</td></tr></table></td></tr></table>"
    assert rows(nested.encode()) == [["Title", ""], ["NAME", "QTY"]]


def test_reads_first_sheet_of_excel_2003_xml_with_skipped_cells():
    assert rows(XML_2003.encode()) == [
        ["Report", "", "end"],
        ["NAME", "", "DATE"],
        ["Bolt", "", "2003-01-05 00:00:00"],
    ]


def test_xml_external_entities_are_not_loaded(tmp_path):
    secret = tmp_path / "secret.txt"
    secret.write_text("TOPSECRET")
    doctype = f'<!DOCTYPE x [<!ENTITY e SYSTEM "{secret.as_uri()}">]>'
    attack = XML_2003.replace("<Workbook", doctype + "<Workbook", 1).replace("Bolt", "&e;")
    try:
        result = str(rows(attack.encode()))
    except UnreadableFileError:
        return
    assert "TOPSECRET" not in result


def test_csv_with_title_line_quotes_and_old_windows_encoding():
    text = 'Report\r\nNAME,QTY\r\n"Bolt, café",5\r\n'
    assert rows(text.encode("cp1252")) == [["Report", ""], ["NAME", "QTY"], ["Bolt, café", "5"]]


def test_semicolon_csv_with_decimal_commas():
    assert rows(b"NAME;QTY;PRICE\n1;1,5;2,5\n2;3,5;4,5\n")[1] == ["1", "1,5", "2,5"]


def test_xlsx_with_nonstandard_styles_falls_back_to_second_reader():
    styles = (
        b'<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<fills><fill><patternFill patternType="bogus"/></fill></fills></styleSheet>'
    )
    source = zipfile.ZipFile(io.BytesIO(make_xlsx()))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as target:
        for name in source.namelist():
            data = source.read(name)
            target.writestr(name, styles if name == "xl/styles.xml" else data)
    assert rows(out.getvalue()) == ROWS


@pytest.mark.parametrize("ext", ["xls", "xlsx", "xlsb", "ods"])
def test_password_protected_file_says_so(ext):
    with pytest.raises(UnreadableFileError, match="password"):
        read_workbook((FIXTURES / f"password.{ext}").read_bytes())


@pytest.mark.parametrize(
    "content",
    [
        pytest.param(b"", id="empty"),
        pytest.param(b" \r\n ", id="blank"),
        pytest.param(b"%PDF-1.4\n\x00\x01\x02", id="pdf"),
        pytest.param(b"PK\x03\x04 not a zip", id="broken-zip"),
        pytest.param(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 600, id="broken-xls"),
        pytest.param(make_xls()[:1500], id="truncated-xls"),
        pytest.param(b"<html><body>Please log in</body></html>", id="html-without-table"),
        pytest.param(XML_2003.encode()[:400], id="truncated-xml"),
        pytest.param(b"<?xml version='1.0'?><note>hi</note>", id="other-xml"),
        pytest.param(b"\xff\xfe\x00", id="broken-utf16"),
        pytest.param(make_xls([]), id="xls-with-empty-sheet"),
    ],
)
def test_unusable_file_raises_a_clear_error(content):
    with pytest.raises(UnreadableFileError) as error:
        read_workbook(content)
    assert len(str(error.value)) > 10


def test_damaged_xlsb_that_panics_the_library_raises_a_clear_error():
    with pytest.raises(UnreadableFileError, match="damaged"):
        read_workbook((FIXTURES / "damaged.xlsb").read_bytes())


def test_word_document_zip_is_rejected():
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as target:
        target.writestr("word/document.xml", "<x/>")
    with pytest.raises(UnreadableFileError, match="not a spreadsheet"):
        read_workbook(out.getvalue())
