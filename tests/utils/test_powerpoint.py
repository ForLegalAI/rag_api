"""PowerPointLoader: what a slide says, what is left out, and hostile files."""

import copy
import datetime
import io
import zipfile

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml import parse_xml
from pptx.util import Inches

from app.utils import ooxml, powerpoint
from app.utils.document_loader import get_loader, process_documents
from app.utils.powerpoint import PowerPointError, PowerPointLoader
from tests.utils.pptx_fixtures import (
    BLANK,
    CONTENT,
    PPTX,
    TITLE_ONLY,
    deck,
    edited,
    saved,
)

A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'


@pytest.fixture
def load(tmp_path):
    def _load(data, raw_text=True):
        path = tmp_path / "a.pptx"
        path.write_bytes(data if isinstance(data, bytes) else saved(data))
        return PowerPointLoader(str(path), raw_text=raw_text).load()

    return _load


@pytest.fixture
def text(load):
    return lambda data: "\n".join(d.page_content for d in load(data))


@pytest.fixture
def new():
    """A presentation and a slide on it."""

    def _new(layout=BLANK):
        presentation = Presentation()
        return presentation, presentation.slides.add_slide(
            presentation.slide_layouts[layout]
        )

    return _new


def box(slide, text, x=1, y=1, width=2):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(width), Inches(0.5))
    shape.text_frame.text = text
    return shape


# --- slides ---------------------------------------------------------------------------
def test_one_document_per_slide_with_its_number(load):
    documents = load(deck(("Nároky", "pokuta\núrok"), (None, None), ("Závěr", None)))
    assert [d.page_content for d in documents] == [
        "## Slide 1: Nároky\n\n- pokuta\n- úrok\n",
        "## Slide 2\n",
        "## Slide 3: Závěr",
    ]
    assert [d.metadata["page"] for d in documents] == [1, 2, 3]


def test_embedding_leaves_out_empty_slides_and_keeps_the_numbers(load):
    data = deck(("Nároky", "pokuta"), (None, None), ("Závěr", None))
    documents = load(data, raw_text=False)
    assert [d.metadata["page"] for d in documents] == [1, 3]


def test_slides_are_in_the_order_of_the_show_not_of_the_files(text):
    presentation = Presentation(io.BytesIO(deck(("A", None), ("B", None))))
    ids = presentation.slides._sldIdLst
    ids.append(ids[0])
    assert text(presentation) == "## Slide 1: B\n\n## Slide 2: A"


def test_a_presentation_without_slides(load):
    assert [d.page_content for d in load(Presentation())] == [""]


# --- placeholders -----------------------------------------------------------------------
@pytest.mark.parametrize(
    "title, body",
    [
        ("Click to add title", "Click to add text"),
        ("Click to edit Master title style", "Click to edit Master text styles"),
        ("Click to edit the title text format", "Klepnutím lze upravit styl."),
        (
            "Kliknutím lze upravit styl.",
            "Klepnutím lze upravit styly předlohy textu.\nDruhá úroveň\nTřetí úroveň",
        ),
        ("Kliknutím přidáte nadpis", "Kliknutím pridáte text"),
    ],
)
def test_prompts_copied_onto_a_slide_are_left_out(text, title, body):
    assert text(deck((title, body))) == "## Slide 1"


@pytest.mark.parametrize(
    "title",
    [
        "Click to add a party to the contract",
        "Click Media s.r.o.",
        "Kliknutím na tlačítko souhlasíte",
        "Text",
    ],
)
def test_a_typed_title_that_resembles_a_prompt_stays(text, title):
    assert text(deck((title, None))) == f"## Slide 1: {title}"


def test_a_title_equal_to_the_text_of_its_layout_stays(text):
    presentation = Presentation()
    layout = presentation.slide_layouts[CONTENT]
    layout.placeholders[0].text = "Agenda"
    layout.placeholders[1].text = "Click here and name the parties"
    slide = presentation.slides.add_slide(layout)
    slide.shapes.title.text = "Agenda"
    slide.placeholders[1].text = "Click here and name the parties"
    assert text(presentation) == "## Slide 1: Agenda"


def test_a_prompt_in_a_text_box_was_typed(text, new):
    presentation, slide = new()
    box(slide, "Click to add title")
    assert "Click to add title" in text(presentation)


def test_footers_once_and_no_slide_numbers_or_automatic_dates(text):
    presentation = Presentation()
    for number in (1, 2):
        layout = presentation.slide_layouts[CONTENT]
        slide = presentation.slides.add_slide(layout)
        slide.shapes.title.text = f"T{number}"
        for shape in layout.placeholders:
            if shape.placeholder_format.type in (13, 15, 16):
                slide.shapes._spTree.append(copy.deepcopy(shape._element))
        for shape in slide.placeholders:
            kind = shape.placeholder_format.type
            if kind == 13:
                shape.text_frame.text = str(number)
            elif kind == 15:
                shape.text_frame.text = "Důvěrné"
            elif kind == 16 and number == 2:
                shape.text_frame.text = "1. 3. 2026"
            elif kind == 16:
                paragraph = shape.text_frame.paragraphs[0]._p
                for run in list(paragraph):
                    paragraph.remove(run)
                paragraph.append(
                    parse_xml(
                        f'<a:fld {A} id="{{0}}" type="datetime1"><a:t>9. 9.</a:t></a:fld>'
                    )
                )
    assert text(presentation) == (
        "## Slide 1: T1\n\n[footer: Důvěrné]\n\n## Slide 2: T2\n\n[date: 1. 3. 2026]"
    )


# --- text ---------------------------------------------------------------------------------
def test_levels_numbers_strikes_and_breaks(text, new):
    presentation, slide = new()
    body = box(slide, "").text_frame._txBody
    for p in list(body.p_lst):
        body.remove(p)
    number = '<a:pPr lvl="{}"><a:buAutoNum type="{}"/></a:pPr>'
    for xml in (
        f"{number.format(0, 'arabicPeriod')}<a:r><a:t>první</a:t></a:r>",
        f"{number.format(1, 'alphaLcParenR')}<a:r><a:t>a</a:t></a:r>",
        f"{number.format(1, 'alphaLcParenR')}<a:r><a:t>b</a:t></a:r>",
        f"{number.format(0, 'arabicPeriod')}<a:r><a:t>druhý</a:t></a:r><a:br/>"
        '<a:r><a:rPr strike="sngStrike"/><a:t>škrt</a:t></a:r>',
        f"{number.format(1, 'romanUcPeriod')}<a:r><a:t>c</a:t></a:r>",
        "<a:r><a:t># není nadpis</a:t></a:r>",
    ):
        body.append(parse_xml(f"<a:p {A}>{xml}</a:p>"))
    assert text(presentation) == (
        "## Slide 1\n\n1. první\n  a) a\n  b) b\n2. druhý\n   ~~škrt~~\n  I. c\n"
        "\\# není nadpis"
    )


@pytest.mark.parametrize(
    "kind, value, expected",
    [
        ("alphaUcPeriod", 28, "BB."),
        ("romanLcParenBoth", 1994, "(mcmxciv)"),
        ("arabicParenR", 3, "3)"),
    ],
)
def test_list_numbers(kind, value, expected):
    assert powerpoint._number(kind, value) == expected


def test_shapes_are_read_from_top_to_bottom_and_left_to_right(text, new):
    presentation, slide = new()
    box(slide, "dole", 1, 5)
    box(slide, "vpravo", 5, 1)
    box(slide, "vlevo", 1, 1.05)
    group = slide.shapes.add_group_shape()
    shape = group.shapes.add_textbox(Inches(1), Inches(3), Inches(2), Inches(1))
    shape.text_frame.text = "ve skupině"
    assert text(presentation).split("\n\n")[1:] == [
        "vlevo",
        "vpravo",
        "ve skupině",
        "dole",
    ]


def test_what_is_hidden_is_marked(text, new):
    presentation, slide = new(TITLE_ONLY)
    slide.shapes.title.text = "Interní"
    slide._element.set("show", "0")
    box(slide, "vedle", -5, 3)
    hidden = box(slide, "skrytý", 1, 5)
    hidden._element.nvSpPr.cNvPr.set("hidden", "1")
    assert text(presentation) == (
        "## Slide 1: Interní (hidden slide)\n\n[not visible on the slide]\nvedle\n\n"
        "[not visible on the slide]\nskrytý"
    )


def test_speaker_notes_are_labelled(text, new):
    presentation, slide = new(TITLE_ONLY)
    slide.shapes.title.text = "Nároky"
    slide.notes_slide.notes_text_frame.text = "Hrozí promlčení.\nNeříkat."
    assert text(presentation) == (
        "## Slide 1: Nároky\n\n[speaker notes]\nHrozí promlčení.\nNeříkat."
    )


P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
P188 = 'xmlns:p="http://schemas.microsoft.com/office/powerpoint/2018/8/main"'


@pytest.mark.parametrize(
    "authors, comments, kind",
    [
        (
            f'<p:cmAuthorLst {P}><p:cmAuthor id="7" name="Novák"/></p:cmAuthorLst>',
            f'<p:cmLst {P}><p:cm authorId="7"><p:text>Ověřit</p:text></p:cm>'
            '<p:cm authorId="7"><p:text>částku</p:text></p:cm></p:cmLst>',
            "commentAuthors",
        ),
        (
            f'<p:authorLst {P188}><p:author id="7" name="Novák"/></p:authorLst>',
            f'<p:cmLst {P188} {A}><p:cm authorId="7"><p:replyLst>'
            '<p:reply authorId="7"><p:txBody><a:p><a:r><a:t>částku</a:t></a:r></a:p>'
            "</p:txBody></p:reply></p:replyLst><p:txBody><a:p><a:r><a:t>Ověřit</a:t>"
            "</a:r></a:p></p:txBody></p:cm></p:cmLst>",
            "authors",
        ),
    ],
)
def test_comments_name_their_authors(text, authors, comments, kind):
    def relate(name, content):
        extra = {
            "ppt/_rels/presentation.xml.rels": (kind, "authors.xml"),
            "ppt/slides/_rels/slide1.xml.rels": ("comments", "../c.xml"),
        }.get(name)
        if extra:
            relation = f'<Relationship Id="x" Type="r/{extra[0]}" Target="{extra[1]}"/>'
            content = content.replace(
                b"</Relationships>", relation.encode() + b"</Relationships>"
            )
        return content

    data = edited(
        deck(("T", None)),
        relate,
        add={"ppt/authors.xml": authors, "ppt/c.xml": comments},
    )
    assert text(data) == (
        "## Slide 1: T\n\n[comment Novák: Ověřit]\n[comment Novák: částku]"
    )


# --- tables, charts, diagrams ---------------------------------------------------------------
def table(slide, rows):
    shape = slide.shapes.add_table(
        len(rows), len(rows[0]), Inches(1), Inches(2), Inches(6), Inches(2)
    )
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            shape.table.cell(r, c).text = value
    return shape.table


def test_a_table_keeps_its_columns(text, new):
    presentation, slide = new()
    table(slide, [["Dlužník", "CZK", "EUR"], ["Beta", "", "4000"], ["a|b", "1\n2", ""]])
    assert text(presentation).split("\n\n")[1] == (
        "| Dlužník | CZK | EUR |\n|---|---|---|\n| Beta |  | 4000 |\n| a\\|b | 1<br>2 |  |"
    )


def test_labels_of_merged_cells_are_repeated_but_not_amounts(text, new):
    presentation, slide = new()
    made = table(
        slide,
        [["Rok", "2025", ""], ["Beta", "100", "x"], ["", "", "y"], ["Celkem", "", "z"]],
    )
    made.cell(0, 1).merge(made.cell(0, 2))
    made.cell(1, 0).merge(made.cell(2, 0))
    made.cell(1, 1).merge(made.cell(2, 1))
    made.cell(3, 0).merge(made.cell(3, 1))
    assert text(presentation).split("\n\n")[1].split("\n") == [
        "| Rok | 2025 | 2025 |",
        "|---|---|---|",
        "| Beta | 100 | x |",
        "| Beta |  | y |",
        "| Celkem |  | z |",
    ]


def chart(slide, kind, data):
    size = Inches(1), Inches(1), Inches(3), Inches(3)
    return slide.shapes.add_chart(kind, *size, data).chart


def test_a_chart_gives_its_values(text, new):
    presentation, slide = new()
    data = CategoryChartData(number_format="0.0%")
    data.categories = [datetime.date(2026, 1, 31), datetime.date(2026, 2, 28)]
    data.add_series("Úrok", (0.0825, None))
    data.add_series("Sleva", (0.1, 0.2))
    made = chart(slide, XL_CHART_TYPE.LINE, data)
    made.has_title = True
    made.chart_title.text_frame.text = "Vývoj"
    assert text(presentation) == (
        "## Slide 1\n\n[chart: Vývoj]\n\n|  | Úrok | Sleva |\n|---|---|---|\n"
        "| 2026-01-31 | 8.3% [0.0825] | 10.0% |\n| 2026-02-28 |  | 20.0% |"
    )


def test_a_chart_with_groups_of_categories(text, new):
    presentation, slide = new()
    data = CategoryChartData()
    for name, parts in (("ČR", ["Praha", "Brno"]), ("SR", ["Košice"])):
        category = data.add_category(name)
        for part in parts:
            category.add_sub_category(part)
    data.add_series("Spory", (1, 2, 3))
    chart(slide, XL_CHART_TYPE.BAR_CLUSTERED, data)
    assert "| ČR / Brno | 2 |\n| SR / Košice | 3 |" in text(presentation)


def test_a_chart_of_points(text, new):
    presentation, slide = new()
    data = XyChartData()
    for name, points in (("A", [(1.5, 2)]), ("B", [(9, 4)])):
        series = data.add_series(name)
        for point in points:
            series.add_data_point(*point)
    chart(slide, XL_CHART_TYPE.XY_SCATTER, data)
    assert "| x | A |\n|---|---|\n| 1.5 | 2 |" in text(presentation)
    assert "| x | B |\n|---|---|\n| 9 | 4 |" in text(presentation)


def test_a_diagram_is_an_outline():
    point = '<d:pt modelId="{}"{}><d:t><a:p><a:r><a:t>{}</a:t></a:r></a:p></d:t></d:pt>'
    link = '<d:cxn srcId="{}" destId="{}" srcOrd="{}"/>'
    root = ooxml.ET.fromstring(
        f'<d:dataModel xmlns:d="d" {A}><d:ptLst>'
        + point.format(0, ' type="doc"', "")
        + point.format(1, "", "Soud")
        + point.format(2, "", "Senát")
        + point.format(3, "", "Žalobce")
        + point.format(4, ' type="parTrans"', "ne")
        + point.format(5, "", "Bez vazby")
        + "</d:ptLst><d:cxnLst>"
        + link.format(0, 3, 0)
        + link.format(0, 1, 1)
        + link.format(1, 2, 0)
        + link.format(2, 1, 0)  # a circle
        + "</d:cxnLst></d:dataModel>"
    )
    assert powerpoint._diagram(root) == [
        "- Žalobce",
        "- Soud",
        "  - Senát",
        "- Bez vazby",
    ]


def test_a_slide_that_is_only_a_picture_says_so(text, new):
    from PIL import Image

    picture = io.BytesIO()
    Image.new("RGB", (9, 9)).save(picture, "PNG")
    presentation, slide = new()
    slide.shapes.add_picture(picture, 0, 0)
    assert text(presentation) == ("## Slide 1\n\n[a picture on this slide is not read]")


# --- chunks -----------------------------------------------------------------------------------
def test_a_long_slide_is_cut_into_parts_that_stand_alone(load, new):
    presentation, slide = new(TITLE_ONLY)
    slide.shapes.title.text = "Nároky"
    rows = [["Dlužník", "CZK"], *([f"Firma {n}", str(n)] for n in range(150))]
    table(slide, rows)
    notes = [f"Poznámka {n} " + "slovo " * 20 for n in range(30)] + ["dlouhá " * 900]
    slide.notes_slide.notes_text_frame.text = "\n".join(notes)
    chunks = load(presentation, raw_text=False)
    assert len(chunks) > 5
    for chunk in chunks:
        assert chunk.metadata["page"] == 1
        assert len(chunk.page_content) <= powerpoint.CHUNK_SIZE - 250
        assert chunk.page_content.startswith("## Slide 1: Nároky\n\n")
        if "| Firma" in chunk.page_content:
            assert "| Dlužník | CZK |\n|---|---|\n| Firma" in chunk.page_content
        if "Poznámka" in chunk.page_content or "dlouhá" in chunk.page_content:
            assert "[speaker notes]\n" in chunk.page_content
    joined = "\n".join(c.page_content for c in chunks)
    assert all(joined.count(f"| Firma {n} | {n} |") == 1 for n in range(150))
    assert joined.count("dlouhá") == 900 and joined.count("slovo") == 600


def test_the_whole_text_from_stored_chunks(load):
    chunks = load(deck(("A", "x " * 2000), ("B", "y")), raw_text=False)
    for chunk in chunks:
        chunk.metadata["page"] -= 1  # as /embed stores them
    whole = process_documents(chunks)
    assert whole.count("## Slide 1: A") == 1 and whole.count("# PAGE 1\n") == 1
    assert "# PAGE 2\n\n## Slide 2: B\n\n- y" in whole
    assert whole.partition("# PAGE")[2].count("x") == 2000


# --- files that cannot be read ----------------------------------------------------------------
@pytest.mark.parametrize(
    "data, message",
    [
        (b"", "empty"),
        (b"<html>", "not a PowerPoint"),
        (b"PK\x03\x04 cut", "damaged"),
        (ooxml.OLE + b"\0" * 600, "damaged"),
        (deck(("A", "b"))[:-300], "damaged"),
    ],
)
def test_unreadable_files(load, data, message):
    with pytest.raises(PowerPointError, match=message):
        load(data)


def test_a_zip_of_another_kind(load):
    for names, message in ((["a.txt"], "not a PowerPoint"), (["content.xml"], ".odp")):
        data = io.BytesIO()
        with zipfile.ZipFile(data, "w") as archive:
            for name in names:
                archive.writestr(name, "x")
        with pytest.raises(PowerPointError, match=message):
            load(data.getvalue())


def test_ole_files(load, monkeypatch):
    for encrypted, message in ((True, "password"), (False, r"\.ppt\).*save it as")):
        monkeypatch.setattr(
            powerpoint, "has_encrypted_package", lambda *_, answer=encrypted: answer
        )
        with pytest.raises(PowerPointError, match=message):
            load(ooxml.OLE + b"\0" * 600)


@pytest.mark.parametrize(
    "name",
    ["ppt/slides/slide1.xml", "ppt/slideLayouts/slideLayout2.xml"],
)
def test_a_missing_part_is_not_passed_over(load, name):
    data = edited(deck(("A", "b")), lambda n, c: None if n == name else c)
    with pytest.raises(PowerPointError, match="damaged"):
        load(data)


def test_a_doctype_is_refused(load):
    def add(name, content):
        if name == "ppt/slides/slide1.xml":
            content = b'<!DOCTYPE x [<!ENTITY a "b">]>' + content.partition(b"?>")[2]
        return content

    with pytest.raises(PowerPointError, match="damaged"):
        load(edited(deck(("A", "b")), add))


@pytest.mark.parametrize(
    "limit, value",
    [("_MAX_CHARS", 50), ("_MAX_PART_BYTES", 5000), ("_MAX_ELEMENTS", 100)],
)
def test_limits(load, monkeypatch, limit, value):
    monkeypatch.setattr(powerpoint, limit, value)
    with pytest.raises(PowerPointError, match="too large"):
        load(deck(("A", "text " * 20)))


def test_groups_in_groups_without_end(load):
    def nest(name, content):
        if name == "ppt/slides/slide1.xml":
            at = content.index(b"</p:spTree>")
            nested = b"<p:grpSp>" * 50_000 + b"</p:grpSp>" * 50_000
            content = content[:at] + nested + content[at:]
        return content

    with pytest.raises(PowerPointError, match="too large"):
        load(edited(deck(("A", "b")), nest))


# --- routing --------------------------------------------------------------------------------
@pytest.mark.parametrize(
    "name, content_type",
    [
        ("a.pptx", "text/markdown"),
        ("a.PPSX", ""),
        ("a.potm", ""),
        ("a.ppt", ""),
        ("a.odp", ""),
        ("upload", PPTX),
        ("upload", "application/vnd.ms-powerpoint; charset=binary"),
    ],
)
def test_the_loader_is_chosen(name, content_type):
    loader, known, _ = get_loader(name, content_type, "/tmp/x", raw_text=True)
    assert isinstance(loader, PowerPointLoader)
    assert loader.raw_text and known
