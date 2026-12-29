"""Shared fixtures. WasenderAPI and DynamoDB are always faked: no test uses the network."""
import base64
import io
import time

import boto3
import pandas as pd
import pytest
import requests

ALLOWED_COLUMNS = ["NAME", "QTY", "DATE"]


class FakeTable:
    def __init__(self):
        self.columns = list(ALLOWED_COLUMNS)

    def get_item(self, Key):
        return {"Item": {"type": "columns", "values": list(self.columns)}}

    def put_item(self, Item):
        self.columns = list(Item["values"])


class FakeResponse:
    def __init__(self, payload, status_code=200):
        self._payload = payload
        self.status_code = status_code
        self.text = str(payload)

    def json(self):
        return self._payload


class FakeWasender:
    """Records each message together with the workbook that was uploaded for it."""

    def __init__(self):
        self.sent = []
        self._last_upload = None

    def post(self, url, headers=None, json=None, timeout=None):
        if url.endswith("/api/upload"):
            encoded = json["base64"].split("base64,", 1)[1]
            self._last_upload = base64.b64decode(encoded)
            return FakeResponse({"success": True, "publicUrl": "https://example.test/f.xlsx"})
        frame = pd.read_excel(io.BytesIO(self._last_upload), dtype=str, engine="openpyxl")
        self.sent.append({**json, "frame": frame})
        return FakeResponse({"success": True})


@pytest.fixture
def table(monkeypatch):
    fake = FakeTable()
    resource = type("Resource", (), {"Table": lambda self, name: fake})()
    monkeypatch.setattr(boto3, "resource", lambda *args, **kwargs: resource)
    return fake


@pytest.fixture
def wasender(monkeypatch):
    fake = FakeWasender()
    monkeypatch.setattr(requests, "post", fake.post)
    return fake


@pytest.fixture
def sleeps(monkeypatch):
    """Skip and record the app's pauses. Streamlit's runner polls with short sleeps, so keep those."""
    calls = []
    real_sleep = time.sleep
    monkeypatch.setattr(
        time, "sleep", lambda s: calls.append(s) if s >= 1 else real_sleep(s)
    )
    return calls


@pytest.fixture
def sender_env(monkeypatch):
    values = {"LABEL": "Test sender", "API_KEY": "test-key", "SESSION_ID": "s1", "TO": "test-group"}
    for name, value in values.items():
        monkeypatch.setenv(f"WASENDER_SENDER_VISH_{name}", value)
        monkeypatch.delenv(f"WASENDER_SENDER_ASHTIN_{name}", raising=False)
