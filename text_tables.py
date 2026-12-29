"""Parsers for text-based files that Excel opens: delimited text, HTML and Excel 2003 XML."""
import csv
import io
from collections import Counter
from itertools import islice

import pandas as pd
from lxml import etree, html

DELIMITERS = (",", "\t", ";", "|")
PROSE_DELIMITERS = (";", "|")
DELIMITER_SAMPLE_ROWS = 300
SS = "{urn:schemas-microsoft-com:office:spreadsheet}"
MAX_EXCEL_COLUMNS = 16384
LINE_BREAK_TAGS = {"br", "p", "div", "li"}
SKIPPED_TAGS = {"table", "style", "script"}  # nested tables are read as tables themselves

# The default limit rejects files where one stray quote makes a very long field
csv.field_size_limit(2**31 - 1)


def parse_delimited(text: str) -> pd.DataFrame:
    delimiter = _detect_delimiter(text)
    width = max(len(row) for row in _split_rows(text, delimiter))
    return pd.read_csv(
        io.StringIO(text), sep=delimiter, dtype=str, header=None, names=range(width)
    )


def _split_rows(text: str, delimiter: str):
    # newline=None also accepts the bare carriage returns of old Mac exports
    return csv.reader(io.StringIO(text, newline=None), delimiter=delimiter)


def _detect_delimiter(text: str) -> str:
    """Pick the delimiter that splits the most rows into the same number of fields."""
    return max(DELIMITERS, key=lambda delimiter: _consistency(text, delimiter))


def _consistency(text: str, delimiter: str) -> tuple[int, int]:
    """Return (rows sharing the most common width, that width), or (0, 0) if unsuitable."""
    sample = [row for row in islice(_split_rows(text, delimiter), DELIMITER_SAMPLE_ROWS) if row]
    widths = Counter(len(row) for row in sample if len(row) > 1)
    count, width = max(((count, width) for width, count in widths.items()), default=(0, 0))

    # "red; blue" under a one-word heading is prose, not two columns
    splits_first_row = bool(sample) and len(sample[0]) > 1
    if delimiter in PROSE_DELIMITERS and not splits_first_row and width < 3:
        return 0, 0
    return count, width


def parse_html(text: str) -> pd.DataFrame:
    """Read every table on the page, top to bottom, as Excel does when opening it."""
    parser = html.HTMLParser(encoding="utf-8", huge_tree=True)
    root = html.document_fromstring(text.encode("utf-8"), parser=parser)
    rows = [row for table in root.iter("table") for row in _html_table_rows(table)]
    return _to_frame([row for row in rows if any(row.values())])


def _html_table_rows(table) -> list[dict[int, str]]:
    rows = []
    blocked: dict[int, int] = {}  # column -> rows still covered by a rowspan above
    # Exports often wrap rows or cells in stray tags, so match on the nearest table and row
    table_depth = _depth(table, "table") + 1
    for tr in table.xpath(".//tr[count(ancestor::table) = $depth]", depth=table_depth):
        cells: dict[int, str] = {}
        still_blocked = {col: left - 1 for col, left in blocked.items() if left > 1}
        column = 0
        row_depth = _depth(tr, "tr") + 1
        cell_query = ".//*[self::td or self::th][count(ancestor::tr) = $depth]"
        for cell in tr.xpath(cell_query, depth=row_depth):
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
    return " ".join("".join(_text_parts(cell)).split())


def _text_parts(node):
    yield node.text or ""
    for child in node:
        is_break = child.tag in LINE_BREAK_TAGS
        if is_break:
            yield " "
        if isinstance(child.tag, str) and child.tag not in SKIPPED_TAGS:  # comments have no str tag
            yield from _text_parts(child)
        if is_break:
            yield " "
        yield child.tail or ""


def _depth(node, tag: str) -> int:
    return sum(1 for _ in node.iterancestors(tag))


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
