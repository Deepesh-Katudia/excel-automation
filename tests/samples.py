"""Builders for small workbooks in each supported format."""
import io

import pandas as pd
import xlwt

ROWS = [["Report", "", ""], ["NAME", "SECRET", "QTY"], ["Bolt", "x", "5"], ["Nut", "y", "7"]]


def make_xls(rows=ROWS) -> bytes:
    book = xlwt.Workbook()
    sheet = book.add_sheet("Sheet1")
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            sheet.write(r, c, value)
    out = io.BytesIO()
    book.save(out)
    return out.getvalue()


def make_xlsx(rows=ROWS) -> bytes:
    return _make_with_pandas(rows, "openpyxl")


def make_ods(rows=ROWS) -> bytes:
    return _make_with_pandas(rows, "odf")


def make_text(rows=ROWS, sep=",") -> bytes:
    return "\r\n".join(sep.join(row) for row in rows).encode()


def _make_with_pandas(rows, engine) -> bytes:
    out = io.BytesIO()
    pd.DataFrame(rows).to_excel(out, index=False, header=False, engine=engine)
    return out.getvalue()
