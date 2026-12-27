"""A document with AutoSave on answers `autosave: true` beside `saved`, so
that nobody is told that a document Word saves by itself is unsaved."""

from types import SimpleNamespace

import pytest

from ms_word_mcp.tools import _autosave, _vba, documents

URL = "https://d.docs.live.net/1/Report.docx"
MAC_DOC = SimpleNamespace(saved=SimpleNamespace(get=lambda: False))


@pytest.mark.parametrize("on", [True, -1])
def test_a_document_word_saves_answers_autosave(word, on):
    word.doc.Saved, word.doc.AutoSaveOn = False, on
    assert documents._doc_summary(word.doc)["autosave"] is True
    assert documents._doc_summary(word.doc)["saved"] is False


def test_a_document_the_user_saves_answers_saved(word):
    word.doc.Saved, word.doc.AutoSaveOn = False, False
    assert documents._doc_summary(word.doc)["saved"] is False
    del word.doc.AutoSaveOn  # a Word before AutoSave
    assert _autosave.com_save_state(word.doc) == {"saved": False}


@pytest.fixture
def asked(monkeypatch):
    seen = []

    def batch(document, operations):
        seen.append((document, operations))
        return [True]
    monkeypatch.setattr(_vba, "batch", batch)
    return seen


def test_the_mac_asks_the_bridge(asked):
    assert _autosave.mac_save_state(MAC_DOC, URL) == {"saved": False, "autosave": True}
    assert asked == [(URL, [("get", "", "AutoSaveOn")])]


def test_the_bridge_is_not_asked_about_a_local_document(asked):
    assert _autosave.mac_save_state(MAC_DOC, "/Users/a/Report.docx") == {"saved": False}
    assert asked == []


def test_without_the_bridge_it_is_answered_like_off(monkeypatch):
    def refuse(document, operations):
        raise _vba.Unavailable("no bridge")
    monkeypatch.setattr(_vba, "batch", refuse)
    assert _autosave.mac_save_state(MAC_DOC, URL) == {"saved": False}


class _CountedDoc:
    """Counting its words marks it changed, as Word does."""

    def __init__(self, saved):
        self.Saved = saved

    def count(self):
        self.Saved = False

    def read(self):
        with _autosave.left_saved(lambda: self.Saved, lambda v: setattr(self, "Saved", v)):
            self.count()
        return self.Saved


def test_counting_words_leaves_a_saved_document_saved():
    assert _CountedDoc(True).read() is True


def test_a_document_with_changes_stays_unsaved():
    assert _CountedDoc(False).read() is False
