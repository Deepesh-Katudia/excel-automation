"""Find the header row of a sheet and keep only the allowed columns."""
import re
import unicodedata

import pandas as pd

HEADER_SEARCH_ROWS = 300


def norm(s: str) -> str:
    """Normalise a column name for comparison. Names starting with a symbol become ''."""
    s = unicodedata.normalize("NFKC", str(s or "")).strip()

    if not re.match(r"^[A-Za-z0-9]", s):
        return ""

    s = s.replace("\u00a0", " ")
    s = s.lower()
    s = re.sub(r"[\s._\-]+", " ", s)
    s = re.sub(r"[^a-z0-9 ]+", "", s)
    s = re.sub(r"\s+", " ", s)
    return s


def filter_columns(df: pd.DataFrame, wanted_norm: list[str]) -> pd.DataFrame:
    """Return the rows below the best-matching header row, limited to allowed columns."""
    best_idx = -1
    best_score = -1

    for i in range(min(HEADER_SEARCH_ROWS, len(df))):
        vals = [str(v) for v in df.iloc[i].tolist()]
        score = sum(1 for v in vals if norm(v) in wanted_norm)
        if score > best_score:
            best_idx, best_score = i, score

    if best_idx < 0:
        raise ValueError("Could not find header row matching allow-list")

    header_vals = [str(v) for v in df.iloc[best_idx].tolist()]
    body = df.iloc[best_idx + 1 :].reset_index(drop=True)
    body.columns = header_vals

    nm = {c: norm(c) for c in body.columns}
    keep = [c for c in body.columns if nm[c] in wanted_norm]

    if not keep:
        raise ValueError("No matching columns found")

    return body[keep]
