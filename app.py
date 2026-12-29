import io
import logging
import os
import time
from pathlib import Path

import boto3
import pandas as pd
import streamlit as st
from botocore.exceptions import ClientError
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

from column_filter import filter_columns, norm
from excel_reader import read_workbook
from whatsapp import send_to_whatsapp

# =========================
# AWS DynamoDB Setup
# =========================
dynamodb = boto3.resource("dynamodb", region_name="eu-west-2")
table = dynamodb.Table("allowed_columns")

# =========================
# Page config
# =========================
st.set_page_config(
    page_title="Excel to WhatsApp",
    page_icon="📊",
    layout="centered"
)

logger = logging.getLogger(__name__)

# WasenderAPI allows one message every 5 seconds when account protection is on
SECONDS_BETWEEN_MESSAGES = 7
UPLOAD_TYPES = [
    "xls", "xlsx", "xlsm", "xlsb", "xlt", "xltx", "xltm",
    "ods", "csv", "tsv", "txt", "xml", "htm", "html",
]

# =========================
# Environment variables
# =========================
def load_senders():
    senders = []

    for prefix in ["VISH", "ASHTIN"]:
        label = os.getenv(f"WASENDER_SENDER_{prefix}_LABEL")
        api_key = os.getenv(f"WASENDER_SENDER_{prefix}_API_KEY")
        session_id = os.getenv(f"WASENDER_SENDER_{prefix}_SESSION_ID")
        wa_to = os.getenv(f"WASENDER_SENDER_{prefix}_TO")

        if all([label, api_key, session_id, wa_to]):
            senders.append({
                "label": label,
                "api_key": api_key,
                "session_id": session_id,
                "wa_to": wa_to
            })

    return senders


WASENDER_SENDERS = load_senders()

if not WASENDER_SENDERS:
    st.error("❌ No WhatsApp senders loaded from environment variables.")
    st.stop()
    
# =========================
# Helpers
# =========================
def load_allowed_columns():
    try:
        resp = table.get_item(Key={"type": "columns"})
        return resp.get("Item", {}).get("values", [])
    except ClientError as e:
        st.error(f"DynamoDB read failed: {e}")
        return []


def save_allowed_columns(cols: list[str]):
    table.put_item(
        Item={
            "type": "columns",
            "values": sorted(set(cols))
        }
    )

# =========================
# Excel Processing
# =========================
def process_excel(file_bytes: bytes, wanted_norm: list[str]) -> bytes:
    """Return a new .xlsx holding only the allowed columns."""
    filtered = filter_columns(read_workbook(file_bytes), wanted_norm)
    # Old files can contain control characters that .xlsx does not allow
    cleaned = filtered.map(remove_illegal_characters)
    cleaned.columns = [remove_illegal_characters(name) for name in filtered.columns]

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        cleaned.to_excel(writer, index=False)
        keep_text_as_text(writer.book.active)
    return output.getvalue()


def keep_text_as_text(sheet):
    """Stop text such as "=== Total" or "=HYPERLINK(...)" from becoming a live formula."""
    for row in sheet.iter_rows():
        for cell in row:
            if cell.data_type == "f":
                cell.data_type = "s"


def remove_illegal_characters(value: str) -> str:
    return ILLEGAL_CHARACTERS_RE.sub("", str(value))


def send_files(files, new_names: dict, wanted_norm: list[str], sender: dict):
    """Send each file. A file that fails is reported and the rest still go out."""
    sent = 0
    has_messaged = False

    for file in files:
        filename = (new_names[file.file_id].strip() or Path(file.name).stem) + ".xlsx"
        try:
            with st.spinner(f"Sending {filename}..."):
                workbook = process_excel(file.getvalue(), wanted_norm)
                if has_messaged:
                    time.sleep(SECONDS_BETWEEN_MESSAGES)
                has_messaged = True
                send_to_whatsapp(workbook, filename, sender)
        except Exception as e:
            logger.exception("Could not send an uploaded file")
            st.error(f"❌ {file.name}: {e}")
        else:
            sent += 1
            st.success(f"✅ Sent: {filename} → {sender['label']}")

    if sent < len(files):
        st.warning(f"⚠️ Sent {sent} of {len(files)} files. See the errors above.")

# =========================
# UI
# =========================
st.title("📊 Excel to WhatsApp")
st.markdown("Upload Excel files and send filtered data to WhatsApp.")

# 🔧 INIT SESSION STATE (IMPORTANT)
if "column_added_msg" not in st.session_state:
    st.session_state.column_added_msg = None
    
# -------- Permanent Column Input --------
st.markdown("### ➕ Add Column (Permanent)")

new_col = st.text_input(
    "Enter column name to permanently allow",
    placeholder="e.g. REMARKS, CATEGORY, DATE"
)

if st.button("Add Column Permanently"):
    if not new_col.strip():
        st.warning("Column name cannot be empty")
    else:
        cols = load_allowed_columns()

        # ✅ SUPPORT COMMA-SEPARATED INPUT
        input_cols = [c.strip() for c in new_col.split(",") if c.strip()]
        existing_norms = [norm(c) for c in cols]

        added = []
        for col in input_cols:
            if norm(col) not in existing_norms:
                cols.append(col)
                added.append(col)

        if not added:
            st.warning("All columns already exist")
        else:
            save_allowed_columns(cols)
            st.session_state.column_added_msg = (
                f"✅ Added columns: {', '.join(added)}"
            )
            st.rerun()
            
if st.session_state.column_added_msg:
    st.success(st.session_state.column_added_msg)

# -------- Load Columns --------
DB_COLS = load_allowed_columns()
if not DB_COLS:
    st.warning("⚠️ No allowed columns found in database")

WANTED_NORM = [norm(c) for c in DB_COLS]

st.markdown("### 📱 Select WhatsApp Sender")

if not WASENDER_SENDERS:
    st.error("❌ No WhatsApp senders configured. Please contact admin.")
    st.stop()

labels = [s["label"] for s in WASENDER_SENDERS]

selected_label = st.selectbox(
    "Send files from",
    labels
)

selected_sender = next(
    (s for s in WASENDER_SENDERS if s["label"] == selected_label),
    None
)

if not selected_sender:
    st.error("❌ Selected sender not found. Please contact admin.")
    st.stop()


# -------- File Upload --------
uploaded_files = st.file_uploader(
    "Select Excel Files",
    type=UPLOAD_TYPES,
    accept_multiple_files=True
)

new_names = {}

if uploaded_files:
    st.write("### Rename files (optional)")
    for file in uploaded_files:
        # file_id, not the name: two uploads can share a name
        new_names[file.file_id] = st.text_input(
            f"Rename for {file.name}",
            value=Path(file.name).stem,
            key=file.file_id
        )

# -------- Send Button --------
if st.button("📤 Upload & Send to WhatsApp", type="primary", use_container_width=True):
    if not uploaded_files:
        st.error("⚠️ Please select at least one file")
    else:
        send_files(uploaded_files, new_names, WANTED_NORM, selected_sender)

st.markdown("---")
st.markdown("Built with Streamlit • Powered by WasenderAPI")
