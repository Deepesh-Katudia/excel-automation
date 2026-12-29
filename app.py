import streamlit as st
import os
import io
import pandas as pd
import time
import boto3
from botocore.exceptions import ClientError

from column_filter import filter_columns, norm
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
def process_excel(file_bytes: bytes, wanted_norm: list[str], file_ext: str) -> pd.DataFrame:
    bio = io.BytesIO(file_bytes)

    if file_ext == "csv":
        df = pd.read_csv(bio, dtype=str, header=None)
    else:
        engine = "xlrd" if file_ext == "xls" else "openpyxl"
        df = pd.read_excel(bio, dtype=str, engine=engine, header=None)

    df = df.fillna("")

    return filter_columns(df, wanted_norm)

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
    type=["xlsx", "xls", "csv"],
    accept_multiple_files=True
)

rename_map = {}

if uploaded_files:
    st.write("### Rename files (optional)")
    for file in uploaded_files:
        rename_map[file.name] = st.text_input(
            f"Rename for {file.name}",
            value=file.name.rsplit(".", 1)[0],
            key=file.name
        )

# -------- Send Button --------
if st.button("📤 Upload & Send to WhatsApp", type="primary", use_container_width=True):
    if not uploaded_files:
        st.error("⚠️ Please select at least one file")
    else:
        try:
            for uploaded_file in uploaded_files:
                file_bytes = uploaded_file.read()
                file_ext = uploaded_file.name.rsplit(".", 1)[-1].lower()

                filtered_df = process_excel(file_bytes, WANTED_NORM, file_ext)

                output = io.BytesIO()
                filtered_df.to_excel(output, index=False, engine="openpyxl")
                processed_bytes = output.getvalue()

                base_name = rename_map.get(uploaded_file.name, uploaded_file.name)
                final_filename = base_name + ".xlsx"

                with st.spinner(f"Sending {final_filename}..."):
                    send_to_whatsapp(
                                processed_bytes,
                                final_filename,
                                selected_sender
                            )

                st.success(
                f"✅ Sent: {final_filename} → {selected_sender['label']}"
                )
                time.sleep(7)

        except Exception as e:
            st.error(f"❌ Error: {str(e)}")

st.markdown("---")
st.markdown("Built with Streamlit • Powered by WasenderAPI")
