"""One save-on-close per application, using the marked fixtures only."""

from pathlib import Path

import pytest
import win32file

from tests.live.office_cleanup import DialogWatch

pytestmark = pytest.mark.live


def check_release(srv, path, tool, **target):
    with DialogWatch() as dialogs:
        result = srv.call(tool, save=True, **target)
        assert result["saved_before_close"]
        win32file.CreateFile(path, win32file.GENERIC_READ, 0, None, win32file.OPEN_EXISTING, 0, None).Close()
        info = srv.call("office_inspect_file", path=path, peek_rows=1)
    assert not dialogs.seen, dialogs.seen
    return info


def test_excel_close_release(srv, wb, tmp):
    path = str(Path(tmp) / "release.xlsx")
    srv.call("excel_save_as", workbook=wb, path=path)
    srv.call("excel_write_range", workbook=path, sheet="Data", cells="A1", values=[["saved"]])
    info = check_release(srv, path, "excel_close_workbook", workbook=path)
    assert info["sheets"][0]["peek"][0]["cells"][0]["value"] == "saved"


def test_word_close_release(srv, doc, tmp):
    path = str(Path(tmp) / "release.docx")
    srv.call("word_save_as", document=doc, path=path)
    srv.call("word_insert_text", document=path, text="saved")
    info = check_release(srv, path, "word_close_document", document=path)
    assert info["peek"][0]["text"] == "saved"
