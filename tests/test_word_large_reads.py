"""Measure work performed on fake Word objects independently of machine speed."""

from types import SimpleNamespace as NS

import pytest

from office_live import word_core, word_tables
from tests.history_fakes import Collection


@pytest.mark.parametrize("source", [word_core, word_tables])
def test_table_positions_are_counted_in_one_sweep(monkeypatch, source):
    spans = []
    empty = NS(Count=0)

    def read(start, end):
        spans.append(end - start)
        return NS(Paragraphs=NS(Count=(end - 1) // 100 - start // 100 + 1))

    def table(i):
        return NS(Rows=NS(Count=1), Columns=NS(Count=1), Range=NS(Start=i * 100), Tables=empty,
                  Uniform=True, Cell=lambda r, c: NS(Range=NS(Text="x")))

    doc = NS(Name="test", Path="", Saved=True, ReadOnly=False, TrackRevisions=False, ProtectionType=-1,
             Paragraphs=Collection([NS(OutlineLevel=10)] * 10001), Range=read, Tables=Collection(table(i) for i in range(1, 10001)),
             ComputeStatistics=lambda i: 0, Content=NS(End=1000100), Sections=empty, InlineShapes=empty, Shapes=empty,
             Comments=empty, Revisions=empty, Bookmarks=empty, Fields=empty, Footnotes=empty)
    monkeypatch.setattr(source, "pick_document", lambda name: (None, doc))
    result = word_core.word_get_structure() if source is word_core else word_tables.word_list_tables()
    assert [t["start_paragraph"] for t in result["tables"]] == list(range(2, 10002))
    assert sum(spans) == 1010000


def test_text_conversions_only_see_requested_page(monkeypatch):
    class Text(str):
        def replace(self, *args):
            pytest.fail("whole-document normalization")

    text = Text("A\r😀\x07Б\x0b" * 100000)
    monkeypatch.setattr(word_core, "pick_document", lambda name: (None, NS(Name="test", Content=NS(Text=text))))
    page = word_core.word_read_document(offset=len(text) - 5, max_chars=6)
    assert page["text"] == "\n😀\tБ\n" and page["total_chars"] == len(text) and page["next_offset"] is None
