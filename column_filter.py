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
    # Blank headers normalise to "", so "" must never count as an allowed column.
    wanted = set(wanted_norm) - {""}
    best_idx = -1
    best_score = -1

    for i in range(min(HEADER_SEARCH_ROWS, len(df))):
        score = sum(1 for v in df.iloc[i] if norm(v) in wanted)
        if score > best_score:
            best_idx, best_score = i, score

    if best_idx < 0:
        raise ValueError("Could not find header row matching allow-list")

    # Select by position: header names can repeat.
    headers = [str(v) for v in df.iloc[best_idx]]
    keep = [i for i, header in enumerate(headers) if norm(header) in wanted]
    if not keep:
        raise ValueError("No matching columns found")

    body = df.iloc[best_idx + 1 :, keep].reset_index(drop=True)
    return body.set_axis([headers[i] for i in keep], axis=1)
