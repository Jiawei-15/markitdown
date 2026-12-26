"""Independent review cases for microsoft/markitdown PR 2517, not release tests."""
from io import BytesIO

import pytest
from markitdown import MarkItDown, StreamInfo


@pytest.fixture(scope="module")
def convert():
    md = MarkItDown(enable_plugins=False)

    def render(text):
        src = BytesIO(text.encode("utf-8"))
        info = StreamInfo(extension=".csv", charset="utf-8")
        return md.convert_stream(src, stream_info=info).markdown

    return render


@pytest.mark.parametrize("eol", ["\n", "\r\n", "\r"], ids=["LF", "CRLF", "CR"])
def test_declared_separator_line_endings(convert, eol):
    src = eol.join(["sep=;", "Item;Price", "Ink;2,50", ""])
    assert convert(src) == "| Item | Price |\n| --- | --- |\n| Ink | 2,50 |"


def test_empty_directive_does_not_consume_header(convert):
    assert convert("sep=\r\nInk,2\r\n") == "| sep= |  |\n| --- | --- |\n| Ink | 2 |"


def test_blank_lines_do_not_spend_record_budget(convert):
    assert convert("\n" * 20 + "Team;Qty\nWest;2\n") == (
        "| Team | Qty |\n| --- | --- |\n| West | 2 |"
    )


def test_keep_ragged_comma_fallback(convert):
    assert convert("a,b\nc,d,e\n") == "| a | b |  |\n| --- | --- | --- |\n| c | d | e |"
