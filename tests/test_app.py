from pathlib import Path

import pytest
from streamlit.testing.v1 import AppTest

from samples import make_text, make_xls, make_xlsx

APP = str(Path(__file__).parent.parent / "app.py")


@pytest.fixture
def app(table, wasender, sleeps, sender_env):
    return AppTest.from_file(APP, default_timeout=30).run()


def upload_and_send(app, *files):
    app.file_uploader[0].set_value(
        [(name, content, "application/octet-stream") for name, content in files]
    ).run()
    button = next(b for b in app.button if "Send" in b.label)
    return button.click().run()


@pytest.mark.parametrize(
    "name, content",
    [("a.xls", make_xls()), ("a.xlsx", make_xlsx()), ("a.csv", make_text()), ("a.xls", make_text(sep="\t"))],
)
def test_uploaded_file_is_filtered_and_sent(app, wasender, name, content):
    upload_and_send(app, (name, content))

    assert [e.value for e in app.error] == []
    assert len(wasender.sent) == 1
    message = wasender.sent[0]
    assert message["fileName"] == "a.xlsx"
    assert message["to"] == "test-group"
    assert message["frame"].columns.tolist() == ["NAME", "QTY"]
    assert message["frame"].values.tolist() == [["Bolt", "5"], ["Nut", "7"]]
