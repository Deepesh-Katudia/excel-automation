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


def test_one_unreadable_file_does_not_stop_the_others(app, wasender, sleeps):
    upload_and_send(app, ("bad.xls", b"\0\1\2"), ("good.xls", make_xls()), ("b.xlsx", make_xlsx()))

    assert not app.exception
    assert [m["fileName"] for m in wasender.sent] == ["good.xlsx", "b.xlsx"]
    assert any("bad.xls" in e.value for e in app.error)
    assert any("Sent 2 of 3" in w.value for w in app.warning)


def test_waits_only_between_messages(app, wasender, sleeps):
    upload_and_send(app, ("a.xls", make_xls()), ("b.xls", make_xls()))
    assert sleeps == [7]


def test_two_files_with_the_same_name_are_both_sent(app, wasender):
    upload_and_send(app, ("a.xls", make_xls()), ("a.xls", make_xls([["NAME"], ["Other"]])))

    assert not app.exception
    assert [m["frame"].iloc[0, 0] for m in wasender.sent] == ["Bolt", "Other"]


def test_control_characters_from_old_files_do_not_block_sending(app, wasender):
    upload_and_send(app, ("a.xls", make_xls([["NAME"], ["Bo\x0blt"]])))
    assert wasender.sent[0]["frame"].values.tolist() == [["Bolt"]]


def test_renamed_file_uses_new_name_and_blank_name_keeps_original(app, wasender):
    app.file_uploader[0].set_value(
        [("a.xls", make_xls(), "x/x"), ("b.xls", make_xls(), "x/x")]
    ).run()
    renames = [t for t in app.text_input if t.label.startswith("Rename")]
    renames[0].set_value("March stock")
    renames[1].set_value("  ")
    next(b for b in app.button if "Send" in b.label).click().run()
    assert [m["fileName"] for m in wasender.sent] == ["March stock.xlsx", "b.xlsx"]


def test_send_without_files_asks_for_one(app, wasender):
    next(b for b in app.button if "Send" in b.label).click().run()
    assert wasender.sent == []
    assert "select at least one file" in app.error[0].value


def test_adding_a_column_saves_it(app, table):
    app.text_input[0].set_value("REMARKS, name").run()
    next(b for b in app.button if "Add" in b.label).click().run()
    assert table.columns == ["DATE", "NAME", "QTY", "REMARKS"]


def test_text_starting_with_equals_is_not_sent_as_a_formula(app, wasender):
    link = '=HYPERLINK("http://example.invalid")'
    upload_and_send(app, ("a.xls", make_text([["NAME", "QTY"], [link, "1"]], sep="\t")))
    assert wasender.sent[0]["frame"].iloc[0, 0] == link
