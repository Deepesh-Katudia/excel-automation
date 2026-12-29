"""Send a workbook to WhatsApp through WasenderAPI."""
import base64

import requests

API_BASE = "https://www.wasenderapi.com/api"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
TIMEOUT_SECONDS = 60


def send_to_whatsapp(file_bytes: bytes, filename: str, sender: dict) -> dict:
    base64_data = base64.b64encode(file_bytes).decode("utf-8")
    headers = {
        "Authorization": f"Bearer {sender['api_key']}",
        "Content-Type": "application/json",
    }

    upload_response = requests.post(
        f"{API_BASE}/upload",
        headers=headers,
        json={"base64": f"data:{XLSX_MIME};base64,{base64_data}"},
        timeout=TIMEOUT_SECONDS,
    )
    if upload_response.status_code >= 300:
        raise RuntimeError(f"Upload failed: {upload_response.text}")

    document_url = upload_response.json().get("publicUrl")
    if not document_url:
        raise RuntimeError("Upload failed: WasenderAPI returned no file link")

    send_response = requests.post(
        f"{API_BASE}/send-message",
        headers=headers,
        json={
            "sessionId": sender["session_id"],
            "to": sender["wa_to"],
            "documentUrl": document_url,
            "fileName": filename,
        },
        timeout=TIMEOUT_SECONDS,
    )
    if send_response.status_code >= 300:
        raise RuntimeError(f"Send failed: {send_response.text}")

    return send_response.json()
