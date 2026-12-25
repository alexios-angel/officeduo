import pytest
from packages import docx, odf, para, report, run, xlsx

from officeduo import Docx, Odt, Xlsx
from officeduo.errors import OfficeError
from officeduo.formats.compare import compare


def test_a_file_and_itself(tmp_path):
    path = report(tmp_path / "a.docx")
    assert compare(Docx(path), Docx(path)) == []
    first, second = Docx(path), Docx(path)
    first.properties["title"] = second.properties["title"] = "Boats"
    second.properties["last_modified_by"] = "Ann"
    assert [d for d in compare(first, second) if d.what == "property"] == []


def test_words_comments_properties_and_parts(tmp_path):
    first = Docx(report(tmp_path / "a.docx"))
    second = Docx(docx(tmp_path / "b.docx", para("New"), para("Harbour report", style="Kop1")))
    second.add_comment("Why?", at="Harbour", author="Ann")
    second.properties["title"] = "Boats"
    found = compare(first, Docx(second.save()))
    assert found[0] == ("text", "paragraph 1", None, "New")
    assert ("text", "paragraph 3", "In teh autumn it fell.", None) in found
    assert ("comment", "paragraph 2", None, "Ann: Why?") in found
    assert ("property", "title", None, "Boats") in found
    assert ("part", "word/comments.xml", None, "there") in found
    assert not [d for d in found if "Harbour report" in (d.first, d.second)]


def test_another_look_is_a_part_and_new_numbers_are_nothing(tmp_path):
    first = Docx(docx(tmp_path / "a.docx", para("Boat")))
    bold = Docx(docx(tmp_path / "b.docx", para(run("Boat", "<w:b/>"))))
    assert compare(first, bold) == [("part", "word/document.xml", "differs", "differs")]
    saved = first.package["word/document.xml"]
    again = Docx(first.path)
    again.package["word/document.xml"].data = saved.data.replace(b"<w:p>", b'<w:p w:rsidR="00A1">')
    assert compare(first, again) == []


def test_cells_and_sheets(tmp_path):
    first, second = Xlsx(xlsx(tmp_path / "a.xlsx")), Xlsx(xlsx(tmp_path / "b.xlsx"))
    second.write("Data!B2", [[13, "=B2*3"]])
    second.write("My notes!A1", [["x"]])
    found = [d for d in compare(first, second) if d.what == "cell"]
    assert found == [
        ("cell", "Data!B2", "12", "13"),
        ("cell", "Data!C2", "=B2*$B$2", "=B2*3"),
        ("cell", "My notes!A1", None, "x"),
    ]


def test_another_format_of_the_same_kind_and_another_kind(tmp_path):
    first = Docx(docx(tmp_path / "a.docx", para("Boat")))
    odt = Odt(odf(tmp_path / "a.odt", "text", "<text:p>Boats</text:p>"))
    assert compare(first, odt)[0] == ("text", "paragraph 1", "Boat", "Boats")
    with pytest.raises(OfficeError, match="different kinds"):
        compare(first, Xlsx(xlsx(tmp_path / "a.xlsx")))
