import pytest

from excel_reader import read_workbook


def rows(text: str) -> list[list[str]]:
    return read_workbook(text.encode()).values.tolist()


def test_single_column_csv_keeps_semicolons_in_its_text():
    assert rows("Remarks\nred; blue\ngreen; pink\n") == [["Remarks"], ["red; blue"], ["green; pink"]]


def test_semicolon_file_with_title_line():
    assert rows("Report\nNAME;QTY;DATE\na;1;x\n")[1] == ["NAME", "QTY", "DATE"]


def test_tab_file_with_title_line():
    assert rows("Report\nNAME\tQTY\na\t1\n")[1] == ["NAME", "QTY"]


def test_old_mac_line_endings():
    assert rows("Name,Qty\rA,1\rB,2\r") == [["Name", "Qty"], ["A", "1"], ["B", "2"]]


def test_stray_quote_after_other_delimiter_does_not_reject_the_file():
    text = 'ID,Note\n1,see |"A\n' + "2,ordinary row\n" * 12000
    assert len(rows(text)) == 12002


@pytest.mark.parametrize("tag", ["font", "form", "div", "span"])
def test_html_rows_and_cells_inside_wrappers_are_kept(tag):
    html = (
        f"<table><tr><th>A</th><th>B</th></tr><{tag}><tr><td>1</td><td>2</td></tr></{tag}>"
        f"<tr><{tag}><td>3</td><td>4</td></{tag}></tr></table>"
    )
    assert rows(html) == [["A", "B"], ["1", "2"], ["3", "4"]]


@pytest.mark.parametrize(
    "cell, expected",
    [
        ("<span>RE</span>MARKS", "REMARKS"),
        ("INV<b>-</b>001", "INV-001"),
        ("a<br>b", "a b"),
        ("<p>a</p><p>b</p>", "a b"),
        ("<style>.x{}</style>a<!-- note -->b", "ab"),
    ],
)
def test_html_cell_text(cell, expected):
    assert rows(f"<table><tr><td>{cell}</td></tr></table>") == [[expected]]
