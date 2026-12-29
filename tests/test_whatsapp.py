import pytest
import requests

from conftest import FakeResponse
from whatsapp import send_to_whatsapp

SENDER = {"label": "T", "api_key": "k", "session_id": "s", "wa_to": "group"}


@pytest.mark.parametrize(
    "responses, message",
    [
        ([FakeResponse({"message": "bad key"}, 401)], "Upload failed"),
        ([FakeResponse({"success": True})], "no file link"),
        ([FakeResponse({"publicUrl": "https://x.test/f"}), FakeResponse({}, 429)], "Send failed"),
    ],
)
def test_api_failures_are_reported(monkeypatch, responses, message):
    queue = iter(responses)
    monkeypatch.setattr(requests, "post", lambda *args, **kwargs: next(queue))
    with pytest.raises(RuntimeError, match=message):
        send_to_whatsapp(b"data", "a.xlsx", SENDER)
