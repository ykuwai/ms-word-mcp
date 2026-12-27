"""Whether Word saves a document by itself.

With AutoSave on (a document on OneDrive or SharePoint), ``Saved`` is false for
a moment after every change and says nothing the user has to act on, yet a model
that reads it tells them the document is not saved. Such a document answers
``autosave: true`` beside ``saved``, which 1.x keeps in its results.
"""

from __future__ import annotations

import logging
from contextlib import contextmanager

logger = logging.getLogger(__name__)


@contextmanager
def left_saved(read, write):
    """A saved document stays saved over a read that marks it changed.

    Counting a document's words or pages turns ``Saved`` false though nothing
    was edited (measured on Word for Mac 16.118): the user is asked to save on
    closing, and with AutoSave on Word writes the file again. ``read`` gives
    ``Saved`` and ``write`` sets it; a document with changes keeps them unsaved.
    """
    was = read()
    try:
        yield
    finally:
        if was and not read():
            write(True)


def _state(on, saved) -> dict:
    return {"saved": bool(saved), **({"autosave": True} if on in (True, -1) else {})}


def com_save_state(doc) -> dict:
    try:
        on = doc.AutoSaveOn
    except Exception:  # noqa: BLE001 - a Word before AutoSave: answered like off
        on = False
    return _state(on, doc.Saved)


def mac_save_state(doc, full_name: str) -> dict:
    """The same on the Mac, where only VBA has AutoSaveOn (Word 16.118's
    scripting dictionary has no such property). The bridge is asked only about
    a document on OneDrive or SharePoint, the only ones Word saves by itself.
    Without the bridge it is not known and answered like off: such a document
    can have AutoSave off, so its address alone does not say."""
    from . import _vba

    on = False
    if any(part in full_name.lower() for part in ("http", "onedrive", "sharepoint")):
        try:
            on = _vba.Remote(full_name).AutoSaveOn
        except Exception:  # noqa: BLE001
            logger.debug("AutoSave could not be read through the VBA bridge", exc_info=True)
    return _state(on, doc.saved.get())
