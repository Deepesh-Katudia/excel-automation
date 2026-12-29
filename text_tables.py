"""Parsers for text-based files that Excel opens: delimited text, HTML and Excel 2003 XML."""
import csv
import io
from collections import Counter

import pandas as pd
from lxml import etree, html

DELIMITERS = (",", "\t", ";", "|")
DELIMITER_SAMPLE_ROWS = 300
SS = "{urn:schemas-microsoft-com:office:spreadsheet}"
MAX_EXCEL_COLUMNS = 16384


def parse_delimited(text: str) -> pd.DataFrame:
    delimiter = _detect_delimiter(text)
    width = max(len(row) for row in csv.reader(io.StringIO(text), delimiter=delimiter))
    return pd.read_csv(
        io.StringIO(text), sep=delimiter, dtype=str, header=None, names=range(width)
    )


def _detect_delimiter(text: str) -> str:
    """Pick the delimiter that splits the most rows into the same number of fields."""

    def consistency(delimiter: str) -> tuple[int, int]:
        reader = csv.reader(io.StringIO(text), delimiter=delimiter)
        sample = (row for _, row in zip(range(DELIMITER_SAMPLE_ROWS), reader))
        widths = Counter(len(row) for row in sample if len(row) > 1)
        return max(((count, width) for width, count in widths.items()), default=(0, 0))

    return max(DELIMITERS, key=consistency)


def parse_html(text: str) -> pd.DataFrame:
    """Read every table on the page, top to bottom, as Excel does when opening it."""
    parser = html.HTMLParser(encoding="utf-8", huge_tree=True)
    root = html.document_fromstring(text.encode("utf-8"), parser=parser)
    rows = [row for table in root.iter("table") for row in _html_table_rows(table)]
    return _to_frame([row for row in rows if any(row.values())])


def _html_table_rows(table) -> list[dict[int, str]]:
    rows = []
    blocked: dict[int, int] = {}  # column -> rows still covered by a rowspan above
    for tr in table.xpath("./tr | ./thead/tr | ./tbody/tr | ./tfoot/tr"):
        cells: dict[int, str] = {}
        still_blocked = {col: left - 1 for col, left in blocked.items() if left > 1}
        column = 0
        for cell in tr.xpath("./td | ./th"):
            while column in blocked:
                column += 1
            cells[column] = _html_cell_text(cell)
            span = min(_span(cell, "colspan"), MAX_EXCEL_COLUMNS)
            rowspan = _span(cell, "rowspan")
            if rowspan > 1:
                still_blocked.update({column + i: rowspan - 1 for i in range(span)})
            column += span
        blocked = still_blocked
        rows.append(cells)
    return rows


def _html_cell_text(cell) -> str:
    """Text of a cell, leaving out nested tables because they are read as tables themselves."""
    parts = cell.xpath(".//text()[count(ancestor::table) = $depth]", depth=_table_depth(cell))
    return " ".join(" ".join(parts).split())


def _table_depth(cell) -> int:
    return sum(1 for _ in cell.iterancestors("table"))


def _span(cell, attribute: str) -> int:
    value = cell.get(attribute, "1").strip()
    return max(int(value), 1) if value.isdecimal() else 1


def parse_spreadsheet_xml(text: str) -> pd.DataFrame:
    """Read the first sheet of an "XML Spreadsheet 2003" file."""
    parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
    # Already decoded, so drop the declaration: its encoding no longer applies.
    body = text[text.index("?>") + 2 :] if text.lstrip().startswith("<?xml") else text
    root = etree.fromstring(body.strip().encode("utf-8"), parser=parser)
    sheet = root.find(f"{SS}Worksheet")
    return _to_frame([_xml_row(row) for row in sheet.iter(f"{SS}Row")])


def _xml_row(row) -> dict[int, str]:
    cells = {}
    column = 0
    for cell in row.iterfind(f"{SS}Cell"):
        column = int(cell.get(f"{SS}Index", column + 1)) - 1
        data = cell.find(f"{SS}Data")
        if data is not None:
            cells[column] = _xml_value(data)
        column += 1 + int(cell.get(f"{SS}MergeAcross", 0))
    return cells


def _xml_value(data) -> str:
    value = "".join(data.itertext())
    if data.get(f"{SS}Type") == "DateTime":
        return value.replace("T", " ").removesuffix(".000")
    return value


def _to_frame(rows: list[dict[int, str]]) -> pd.DataFrame:
    if not rows:
        raise ValueError("no table rows found")
    width = max((column + 1 for row in rows for column in row), default=0)
    if width > MAX_EXCEL_COLUMNS:
        raise ValueError("too many columns")
    return pd.DataFrame([[row.get(i, "") for i in range(width)] for row in rows])
