import asyncio
import json
import sys

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Cm

from word_document_server.core import table_com, word_com
from word_document_server.tools import live_tools

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="Requires Word for Windows")


@pytest.fixture(scope="module")
def word():
    from pywintypes import com_error
    from win32com.client import DispatchEx

    try:
        app = DispatchEx("Word.Application")
    except com_error as exc:
        if exc.hresult in (-2147221005, -2147221164):  # Invalid ProgID / class not registered
            pytest.skip("Microsoft Word is not installed")
        raise
    try:
        yield app
    finally:
        app.Quit(0)


@pytest.fixture
def doc(tmp_path, word):
    path = tmp_path / "Template.docx"
    seed = Document()
    seed.add_paragraph("Before")
    table = seed.add_table(rows=2, cols=2)
    table.style = "Table Grid"
    table.autofit = False
    for column, width in zip(table.columns, (Cm(3), Cm(7))):
        column.width = width
        for cell in column.cells:
            cell.width = width
    header = table.cell(0, 0).merge(table.cell(0, 1))
    header.paragraphs[0].add_run("Header").bold = True
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    table.cell(1, 0).text = "Original"
    seed.save(path)

    opened = word.Documents.Open(str(path), AddToRecentFiles=False)
    try:
        yield opened
    finally:
        opened.Close(0)


def test_duplicate_trailing_table_preserves_format_and_can_be_edited_independently(doc, monkeypatch):
    from win32com.client import GetObject

    path = doc.FullName
    # Bind to the test document in the calling COM apartment, not the user's active Word instance.
    monkeypatch.setattr(word_com, "get_word_app", lambda: GetObject(path).Application)
    result = json.loads(asyncio.run(live_tools.word_live_modify_table(filename=path, table_index=1, operation="duplicate")))
    assert result["success"] and result["new_table_index"] == 2
    assert doc.Tables.Count == 2
    assert doc.Range(doc.Tables.Item(1).Range.End, result["start"]).Text == "\r"
    doc.Tables.Item(2).Cell(2, 1).Range.Text = "Copy"
    doc.Save()

    original, copy = Document(doc.FullName).tables
    assert original.cell(1, 0).text == "Original"
    assert copy.cell(1, 0).text == "Copy"
    assert copy.cell(0, 0).grid_span == 2
    assert copy.cell(0, 0).text == "Header"
    assert copy.cell(0, 0).paragraphs[0].runs[0].bold
    assert copy.rows[0]._tr.xpath("./w:trPr/w:tblHeader")
    assert copy.style.style_id == original.style.style_id
    assert [col.width for col in copy.columns] == [col.width for col in original.columns]


def test_duplicate_before_source_keeps_surrounding_text_outside_table(doc):
    result = table_com.duplicate_table(doc.Tables.Item(1), "2")
    assert result["new_table_index"] == 1
    assert doc.Tables.Count == 2
    assert doc.Range(0, result["start"]).Text == "Be\r"
    assert doc.Range(doc.Tables.Item(1).Range.End, doc.Tables.Item(2).Range.Start).Text == "fore\r"


def test_invalid_destination_leaves_document_unchanged(doc):
    before = doc.Content.Text
    inside = doc.Tables.Item(1).Range.Start + 1
    for position in (str(inside), "-1", "cursor"):
        with pytest.raises(ValueError):
            table_com.duplicate_table(doc.Tables.Item(1), position)
    assert doc.Tables.Count == 1
    assert doc.Content.Text == before
