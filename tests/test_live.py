"""What a document does in a program: the same tests for LibreOffice and for Microsoft Office."""

from datetime import datetime, timedelta

import pytest
from packages import docx, para, xlsx
from test_sheets import BOOK

import officeduo
from officeduo.errors import EngineError, OfficeError

ENGINES = ["libreoffice", "msoffice"]
PDF = b"%PDF-"


@pytest.fixture(
    scope="module",
    params=[pytest.param(name, marks=getattr(pytest.mark, name)) for name in ENGINES],
)
def office(request):
    with officeduo.session(request.param) as office:
        yield office


@pytest.fixture
def paper(office, tmp_path):
    parts = [para("Harbour report"), para("Ferry traffic rose in teh bay."), para("The end of teh")]
    document = office.open(docx(tmp_path / "paper.docx", *parts))
    yield document
    document.close()


@pytest.fixture
def book(office, tmp_path):
    document = office.open(xlsx(tmp_path / "boats.xlsx"))
    yield document
    document.close()


@pytest.fixture
def deck(office):
    document = office.new("presentation")
    yield document
    document.close()


def recent(stamp):
    return abs(datetime.now() - datetime.fromisoformat(stamp[:19])) < timedelta(minutes=2)


# every document


def test_saving_in_other_formats(paper, tmp_path):
    assert paper.replace("teh", "the") == 2
    pdf = paper.save(tmp_path / "paper.pdf")
    assert pdf.read_bytes().startswith(PDF)
    assert paper.path.name == "paper.docx"  # a PDF is a copy
    paper.save(tmp_path / "paper.odt")
    assert paper.path.name == "paper.odt"
    paper.replace("Harbour", "Port")
    paper.save()
    assert "Port report" in officeduo.open(tmp_path / "paper.odt").text
    assert "Harbour report" in officeduo.open(tmp_path / "paper.docx").text
    with pytest.raises(OfficeError, match=r"cannot become a\.xlsx"):
        paper.save(tmp_path / "a.xlsx")


def test_saving_in_place(paper):
    paper.replace("teh", "the")
    assert "teh" in officeduo.open(paper.path).text  # nothing is written before save
    assert paper.save() == paper.path
    assert "teh" not in officeduo.open(paper.path).text


def test_a_new_document_needs_a_name(office, tmp_path):
    document = office.new("text")
    document.add_paragraph("Hello")
    with pytest.raises(OfficeError, match="say where to save it"):
        document.save()
    document.save(tmp_path / "new.docx")
    document.close()
    assert officeduo.open(tmp_path / "new.docx").text == "Hello"
    with pytest.raises(EngineError, match="closed"):
        _ = document.text


# text


def test_text_and_counts(paper):
    assert paper.text.splitlines() == [
        "Harbour report",
        "Ferry traffic rose in teh bay.",
        "The end of teh",
    ]
    counts = paper.counts
    assert (counts["pages"], counts["paragraphs"], counts["words"]) == (1, 3, 12)


def test_replacing_signs_that_programs_read_as_codes(paper):
    long = "x" * 300
    assert paper.replace("teh bay", "^p & \\1 bay") == 1
    assert paper.replace("^p & \\1", long) == 1
    assert paper.replace(long, "a") == 1
    assert paper.replace("whale", "x") == 0
    assert "rose in a bay." in paper.text


def test_paragraphs_in_a_style(paper):
    paper.add_paragraph("More", style="heading 1" if paper_is_word(paper) else "Heading 1")
    paper.save()
    assert officeduo.Docx(paper.path).headings[-1].text == "More"
    with pytest.raises(EngineError, match="no paragraph style 'Nothing'"):
        paper.add_paragraph("x", style="Nothing")


def paper_is_word(document):
    return type(document._opened.session).__name__ != "_Session"


def test_comments_on_words(paper):
    paper.add_comment("Which end?\nReally?", at="end", author="Ann")
    paper.add_comment("Sure?", at="Ferry traffic", author="Ben")
    first, second = paper.comments
    assert (first.where, first.text, first.author, first.anchor) == (
        "page 1",
        "Sure?",
        "Ben",
        "Ferry traffic",
    )
    assert second.text.splitlines() == ["Which end?", "Really?"]
    assert recent(first.date)
    with pytest.raises(EngineError, match="no words 'whale'"):
        paper.add_comment("x", at="whale")
    paper.save()
    assert [c.author for c in officeduo.Docx(paper.path).comments] == ["Ben", "Ann"]


def test_a_thread_is_one_comment(office, tmp_path):
    file = officeduo.Docx(docx(tmp_path / "a.docx", para("Boat"), para("End")))
    file.add_comment("Sure?", at="Boat", author="Ann")
    file.comments[0].reply("Yes.", author="Ben")
    document = office.open(file.save())
    (comment,) = document.comments
    assert (comment.text, [reply.text for reply in comment.replies]) == ("Sure?", ["Yes."])
    document.close()


def test_tracked_changes(paper):
    with paper.tracking():
        assert paper.replace("rose", "fell") == 1
    paper.replace("teh", "the")
    assert paper.track_changes(False) is False
    found = [(change.where, change.kind, change.text) for change in paper.changes]
    assert sorted(found) == [("page 1", "deleted", "rose"), ("page 1", "inserted", "fell")]
    assert recent(paper.changes[0].date)
    assert "Ferry traffic fell in the bay." in paper.text  # deleted words do not show
    paper.reject_changes()
    assert paper.changes == []
    assert "Ferry traffic rose in the bay." in paper.text


def test_marking_what_differs_and_accepting_it(paper, tmp_path):
    old = docx(
        tmp_path / "old.docx",
        para("Harbour report"),
        para("Ferry traffic fell in teh bay."),
        para("The end of teh"),
    )
    assert paper.mark_changes(since=old) == len(paper.changes) >= 2
    assert "Ferry traffic rose in teh bay." in paper.text
    paper.accept_changes()
    assert paper.changes == []
    assert "Ferry traffic rose in teh bay." in paper.text
    with pytest.raises(OfficeError, match="is not there"):
        paper.mark_changes(since=tmp_path / "none.docx")


# spreadsheets


def test_reading_and_writing_cells(book):
    assert book.read("Data!A1:C3") == [
        ["Boat", "Trips", None],
        ["Heron", 12, 144],
        ["Gull", 20.5, 246],
    ]
    book.write("Data!B2", [[10, "=SUM(B2:B3,1)", "007"], [21], [None, "=2>1", True]])
    assert book.read("Data!B2:D4") == [[10, 32, "007"], [21, 210, None], [None, True, True]]
    assert book.formulas("Data!B2:C4") == [["", "=SUM(B2:B3,1)"], ["", "=B3*$B$2"], ["", "=2>1"]]
    assert book.read("My notes") == []
    assert len(book.read("Data")) == 4


def test_what_would_be_hidden_is_refused(office, tmp_path):
    rows, more = BOOK
    book = office.open(xlsx(tmp_path / "merged.xlsx", rows, behind=more))
    for at, values in (("Data!E1", [["x"]]), ("Data!C1", [["x", "y", "z"]]), ("F2", [["x"]])):
        with pytest.raises(OfficeError, match="is hidden behind the merged cells D1:F2"):
            book.write(at, values)
    with pytest.raises(OfficeError):
        book.write("Data!A6", [[7]])  # a part of an array formula
    assert book.read("Data!C1:D1") == [["Heron 46 1", "Merged"]]
    book.write("Data!C1", [["New", "Also new", None]])
    assert book.read("Data!C1:D1") == [["New", "Also new"]]
    book.close()


def test_a_changed_file_gives_the_new_results(office, tmp_path):
    rows, more = BOOK
    path = xlsx(tmp_path / "old.xlsx", rows, behind=more)
    assert office.convert(path, tmp_path / "old.csv").read_text("utf-8-sig")[:6] == "10,20,"
    book = officeduo.Xlsx(path)
    book.write("A1", [[50]])
    made = office.convert(book.save(tmp_path / "new.xlsx"), tmp_path / "new.csv")
    lines = made.read_text("utf-8-sig").splitlines()
    assert lines[0].startswith("50,100,")
    assert lines[1].startswith("1,51 trips,")
    assert lines[4].startswith("500,")


def test_formulas_across_sheets_and_newer_functions(book):
    book.write("My notes!A1", [["=Data!B2*2", "=STDEV.S(1,2,3)", '="a,b"&"!"', "=SUM({1,2;3,4})"]])
    assert book.read("My notes!A1:D1") == [[24, 1, "a,b!", 10]]
    assert book.formulas("'My notes'!A1:B1") == [["=Data!B2*2", "=STDEV.S(1,2,3)"]]
    book.recalculate()
    book.save()
    assert officeduo.Xlsx(book.path).read("My notes!A1:B1") == [[24, 1]]


def test_sheets(book):
    book.add_sheet("More")
    assert book.sheet_names == ["Data", "My notes", "More"]
    with pytest.raises(OfficeError, match="already"):
        book.add_sheet("more")
    book.remove_sheet("my notes")
    assert book.sheet_names == ["Data", "More"]
    with pytest.raises(OfficeError, match="there is no sheet 'Boats'; the sheets are Data, More"):
        book.read("Boats!A1")
    assert book.counts == {"sheets": 2, "charts": 0}


def test_replacing_leaves_formulas_and_numbers(book):
    book.write("Data!D1", [["Gull Gull"], ["12"], ['="Gull"']])
    assert book.replace("Gull", "Tern") == 3
    assert book.replace("12", "13") == 1
    assert book.replace("a*", "b") == book.replace("?", "b") == 0
    assert book.read("Data!D1:D3") == [["Tern Tern"], ["13"], ["Gull"]]
    assert book.read("Data!B2") == [[12]]


def test_how_cells_look(book):
    book.format("Data!B2:B3", number="0.00", bold=True, color="#1F6FB2", fill="#FFEE00", width=2)
    book.format("Data!A1", align="center")
    book.save()
    import openpyxl

    sheet = openpyxl.load_workbook(book.path)["Data"]
    cell = sheet["B3"]
    assert (cell.number_format, cell.font.b) == ("0.00", True)
    assert (cell.font.color.rgb[2:], cell.fill.fgColor.rgb[2:]) == ("1F6FB2", "FFEE00")
    assert sheet["A1"].alignment.horizontal == "center"
    assert 20 < sheet.column_dimensions["B"].width < 32  # in letters: about 13 to an inch
    with pytest.raises(OfficeError, match="aligned left, center, right"):
        book.format("Data!A1", align="up")


def test_charts(book, tmp_path):
    name = book.add_chart("Data!A1:B3", title="Trips", x_title="Boat", y_title="Number")
    book.add_chart("Data!A1:B3", "bar", at="My notes!B2", size=(4, 3))
    first, second = book.charts
    assert (first.sheet, first.name, first.kind, first.title) == ("Data", name, "column", "Trips")
    assert (second.sheet, second.kind, second.title) == ("My notes", "bar", "")
    assert first.cells in ("Data!A1:B3", "")
    (tmp_path / "Data-9.png").write_bytes(b"mine")
    made = book.chart_images(tmp_path, width=400)
    assert [path.name for path in made] == ["Data-1.png", "My notes-2.png"]
    for path in made:
        data = path.read_bytes()
        assert data.startswith(b"\x89PNG")
        assert abs(int.from_bytes(data[16:20]) - 400) <= 4
    assert (tmp_path / "Data-9.png").read_bytes() == b"mine"
    with pytest.raises(OfficeError, match="a chart is one of"):
        book.add_chart("Data!A1:B3", "cake")


@pytest.mark.parametrize("kind", ["line", "pie", "scatter", "area"])
def test_every_kind_of_chart(book, kind):
    book.write("Data!A2", [[1], [2]])
    book.add_chart("Data!A1:B3", kind, x_title="x")
    assert [chart.kind for chart in book.charts] == [kind]


def test_a_comment_on_a_cell(book):
    book.add_comment("Is this so?", at="Data!B2", author="Ann")
    (comment,) = book.comments
    assert comment.where == "Data!B2"
    assert comment.text in ("Is this so?", "Ann:\nIs this so?")  # Excel cannot sign for others
    with pytest.raises(OfficeError, match="not one cell"):
        book.add_comment("x", at="Data!B2:B3")
    with pytest.raises(EngineError, match="already has a comment"):
        book.add_comment("x", at="Data!B2")
    book.save()
    (comment,) = officeduo.Xlsx(book.path).comments
    assert comment.where == "Data!B2"
    assert "Ann" in (comment.author, comment.text.partition(":")[0])


# presentations


def test_slides(deck, tmp_path):
    assert deck.add_slide("Harbour days", "Boats in teh bay") == 1
    assert deck.add_slide("Trips") == 2
    deck.set_notes(1, "Say teh words.")
    assert deck.replace("teh", "the") == 2
    first, second = deck.slides
    assert (first.number, first.title, first.notes) == (1, "Harbour days", "Say the words.")
    assert first.texts == ["Harbour days", "Boats in the bay"]
    assert (second.title, second.texts, second.notes) == ("Trips", ["Trips"], "")
    assert deck.counts == {"slides": 2}
    deck.save(tmp_path / "days.pptx")
    assert [s.title for s in officeduo.Pptx(tmp_path / "days.pptx").slides] == [
        "Harbour days",
        "Trips",
    ]
    with pytest.raises(EngineError, match="there is no slide 3; there are 2"):
        deck.set_notes(3, "x")


def test_comments_on_a_slide(deck):
    deck.add_slide("Harbour days")
    deck.add_comment("Nice.", at="slide 1", author="Ann")
    (comment,) = deck.comments
    assert (comment.where, comment.text, comment.author) == ("slide 1", "Nice.", "Ann")
    with pytest.raises(OfficeError, match="is not a slide"):
        deck.add_comment("x", at="the end")
    with pytest.raises(EngineError, match="there is no slide 4"):
        deck.add_comment("x", at="slide 4")


# converting


def test_converting_and_pictures(office, tmp_path):
    source = docx(
        tmp_path / "paper.docx",
        para("One"),
        '<w:p><w:r><w:br w:type="page"/></w:r></w:p>',
        para("Two"),
    )
    before = source.read_bytes()
    assert office.convert(source, tmp_path / "paper.odt").is_file()
    assert officeduo.open(tmp_path / "paper.odt").text.startswith("One")
    (tmp_path / "paper-9.png").write_bytes(b"mine")
    pictures = office.images(source, tmp_path, width=300)
    assert [path.name for path in pictures] == ["paper-1.png", "paper-2.png"]
    assert int.from_bytes(pictures[0].read_bytes()[16:20]) == 300
    assert (tmp_path / "paper-9.png").read_bytes() == b"mine"
    assert source.read_bytes() == before
    with pytest.raises(OfficeError, match="to itself"):
        office.convert(source, source)


def test_a_spreadsheet_as_csv(office, tmp_path):
    source = xlsx(tmp_path / "boats.xlsx")
    made = office.convert(source, tmp_path / "boats.csv")
    assert made.read_text("utf-8-sig").splitlines()[:2] == ["Boat,Trips,", "Heron,12,144"]


def test_the_table_and_the_helpers_agree():
    from officeduo.operations import TABLES, check

    assert [line for table in TABLES.values() for line in check(table)] == []
