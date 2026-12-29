"""PowerPointLoader: what a slide says, what is left out, and hostile files."""

import copy
import datetime
import io
import random
import time
import zipfile

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml import parse_xml
from pptx.util import Inches

from app.routes.document_routes import _prepare_documents_sync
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


@pytest.mark.parametrize(
    "kind, expected",
    [
        ("arabicPlain", "3"),
        ("circleNumDbPlain", "(3)"),
        ("thaiAlphaPeriod", "-"),
        ("hebrew2Minus", "-"),
    ],
)
def test_no_list_number_that_is_not_on_the_slide(kind, expected):
    assert powerpoint._number(kind, 3) == expected


M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'


def paragraph(xml):
    return powerpoint._paragraph_text(ooxml.ET.fromstring(f"<a:p {A} {M}>{xml}</a:p>"))


def test_a_formula_does_not_become_another_number():
    def r(text):
        return f"<m:r><m:t>{text}</m:t></m:r>"

    assert (
        paragraph(
            "<a:r><a:t>Úrok = </a:t></a:r><m:oMath>"
            f"<m:sSup><m:sSupPr/><m:e>{r('1.05')}</m:e><m:sup>{r('2')}</m:sup></m:sSup>"
            f"{r('×')}<m:f><m:num>{r('1')}</m:num><m:den>{r('12')}</m:den></m:f></m:oMath>"
        )
        == "Úrok = (1.05)^(2)× (1)/(12)"
    )
    assert (
        paragraph(f"<m:oMath><m:nary><m:e>{r('5')}</m:e></m:nary></m:oMath>")
        == "[a formula is not read]"
    )


def test_formulas_keep_their_brackets():
    def d(marks, *parts):
        inside = "".join(f"<m:e><m:r><m:t>{p}</m:t></m:r></m:e>" for p in parts)
        return paragraph(
            f"<m:oMath><m:d><m:dPr>{marks}</m:dPr>{inside}</m:d></m:oMath>"
        )

    assert d("", "a", "b") == "(a|b)"
    bars = '<m:begChr m:val="|"/><m:endChr m:val="|"/>'
    assert d(bars, "−5") == "|−5|"
    interval = '<m:begChr m:val="["/><m:sepChr m:val=";"/><m:endChr m:val=")"/>'
    assert d(interval, "0", "1") == "[0;1)"
    stack = '<m:f><m:fPr><m:type m:val="noBar"/></m:fPr><m:num/><m:den/></m:f>'
    assert paragraph(f"<m:oMath>{stack}</m:oMath>") == "[a formula is not read]"


@pytest.mark.parametrize(
    "baseline, expected",
    [
        ("30000", "1000^1"),
        ("30%", "1000^1"),  # Strict Open XML
        ("0", "10001"),
        ("0%", "10001"),
        ("-25%", "10001"),
    ],
)
def test_a_footnote_mark_does_not_become_a_digit_of_the_amount(baseline, expected):
    raised = f'<a:r><a:rPr baseline="{baseline}"/><a:t>1</a:t></a:r>'
    assert paragraph(f"<a:r><a:t>1000</a:t></a:r>{raised}") == expected


def test_struck_runs_are_one_and_typed_tildes_stay():
    struck = '<a:r><a:rPr strike="sngStrike"/><a:t>{}</a:t></a:r>'
    assert paragraph(struck.format("a ") + struck.format("b")) == "~~a b~~"
    assert paragraph("<a:r><a:t>x ~~~~ y</a:t></a:r>") == "x ~~~~ y"


def test_a_list_starts_again_under_the_next_point(text, new):
    presentation, slide = new()
    body = box(slide, "").text_frame._txBody
    for p in list(body.p_lst):
        body.remove(p)
    for level, start in ((0, 4), (1, 1), (1, 1), (0, 4), (1, 1)):
        body.append(
            parse_xml(
                f'<a:p {A}><a:pPr lvl="{level}"><a:buAutoNum type="arabicPeriod" '
                f'startAt="{start}"/></a:pPr><a:r><a:t>x</a:t></a:r></a:p>'
            )
        )
    assert text(presentation).split("\n\n")[1] == ("4. x\n  1. x\n  2. x\n5. x\n  1. x")


def test_a_hidden_shape_in_a_group_is_marked(text, new):
    presentation, slide = new()
    group = slide.shapes.add_group_shape()
    shape = group.shapes.add_textbox(0, 0, 9, 9)
    shape.text_frame.text = "interní"
    shape._element.nvSpPr.cNvPr.set("hidden", "1")
    assert "[not visible on the slide]\ninterní" in text(presentation)


def test_alternatives_give_the_one_that_can_be_read(text):
    mc = 'xmlns:mc="mc"'

    def add(name, content):
        if name != "ppt/slides/slide1.xml":
            return content
        shape = "<p:sp><p:txBody><a:p><a:r><a:t>5 000 Kč</a:t></a:r></a:p></p:txBody></p:sp>"
        xml = (
            f"<mc:AlternateContent {mc}><mc:Choice><p:contentPart/></mc:Choice>"
            f"<mc:Fallback>{shape}</mc:Fallback></mc:AlternateContent>"
            f"<mc:AlternateContent {mc}><mc:Choice><p:contentPart/></mc:Choice>"
            "</mc:AlternateContent>"
        )
        return content.replace(b"</p:spTree>", xml.encode() + b"</p:spTree>")

    assert text(edited(deck(("A", None)), add)) == (
        "## Slide 1: A\n\n5 000 Kč\n\n[an object on this slide is not read]"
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


@pytest.mark.parametrize(
    "amount", ["USD 5m", "Kč 500", "Total: 100", "1 000 000 Kč", "2025 Kč"]
)
def test_a_merged_amount_is_never_repeated(text, new, amount):
    presentation, slide = new()
    made = table(
        slide, [["Celkem", amount, ""], ["Pokuta", amount, "x"], ["", "", "y"]]
    )
    made.cell(0, 1).merge(made.cell(0, 2))
    made.cell(1, 1).merge(made.cell(2, 1))
    made.cell(1, 0).merge(made.cell(2, 0))
    assert text(presentation).split("\n\n")[1].split("\n") == [
        f"| Celkem | {amount} |  |",
        "|---|---|---|",
        f"| Pokuta | {amount} | x |",
        "| Pokuta |  | y |",
    ]


def test_a_number_like_a_year_is_repeated_only_in_the_header():
    budget = powerpoint._Budget()
    for years in ("2025", "2025/26", "2025–2026"):
        assert powerpoint._label(years, budget, header=True) == years
        assert powerpoint._label(years, budget) == ""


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


def chart_xml(series, before="", after=""):
    return ooxml.ET.fromstring(
        f'<c:chartSpace xmlns:c="c" {A}>{before}<c:chart><c:plotArea><c:lineChart>'
        f"{series}</c:lineChart>{after}</c:plotArea></c:chart></c:chartSpace>"
    )


def cache(name, kind, *values, code="General"):
    points = "".join(
        f'<c:pt idx="{at}"><c:v>{value}</c:v></c:pt>' for at, value in enumerate(values)
    )
    code = f"<c:formatCode>{code}</c:formatCode>" if kind == "num" else ""
    return (
        f"<c:{name}><c:{kind}Ref><c:{kind}Cache>{code}{points}"
        f"</c:{kind}Cache></c:{kind}Ref></c:{name}>"
    )


@pytest.mark.parametrize(
    "setting, date",
    [
        ("", "2024-01-31"),
        ('<c:date1904 val="0"/>', "2024-01-31"),
        ('<c:date1904 val="1"/>', "2028-02-01"),
        ("<c:date1904/>", "2028-02-01"),
    ],
)
def test_chart_dates_in_both_systems(setting, date):
    series = cache("cat", "num", 45322, code="yyyy\\-mm\\-dd") + cache("val", "num", 7)
    root = chart_xml(f"<c:ser>{series}</c:ser>", before=setting)
    blocks = powerpoint._chart(root, powerpoint._Budget())
    assert blocks[1].endswith(f"| {date} | 7 |")


def test_a_chart_names_its_axes_labels_and_hidden_series():
    def title(text):
        return f"<c:title><c:tx><c:rich><a:p><a:r><a:t>{text}</a:t></a:r></a:p></c:rich></c:tx></c:title>"

    label = (
        '<c:dLbls><c:dLbl><c:idx val="1"/><c:tx><c:rich><a:p><a:r><a:t>odhad</a:t>'
        "</a:r></a:p></c:rich></c:tx></c:dLbl></c:dLbls>"
    )
    seen = (
        f"<c:ser>{cache('tx', 'str', 'Dluh')}{label}{cache('val', 'num', 1, 2)}</c:ser>"
    )
    hidden = f"<c:ser>{cache('tx', 'str', 'Tajný')}{cache('val', 'num', 3, 4)}</c:ser>"
    root = chart_xml(
        f"{seen}<c:extLst><c:ext>{hidden}</c:ext></c:extLst>",
        after=f"<c:catAx>{title('Rok')}</c:catAx><c:valAx>{title('mil. Kč')}</c:valAx>",
    )
    assert powerpoint._chart(root, powerpoint._Budget()) == [
        "[chart; axes: Rok, mil. Kč]",
        "|  | Dluh | Tajný (hidden in the chart) |\n|---|---|---|\n"
        "| 1 | 1 | 3 |\n| 2 | 2 (odhad) | 4 |",
    ]


def label(at, inside):
    return (
        f'<c:dLbl><c:idx val="{at}"/><c:tx><c:rich><a:p>{inside}</a:p></c:rich></c:tx>'
        "</c:dLbl>"
    )


def test_texts_a_chart_takes_from_cells():
    linked = f"<c:title>{cache('tx', 'str', 'v mil. Kč')}</c:title>"
    field = '<a:fld type="{0}"><a:t>[{0}]</a:t></a:fld>'
    both = (
        field.format("CELLRANGE") + "<a:r><a:t>; </a:t></a:r>" + field.format("VALUE")
    )
    points = "".join(
        f'<c:pt idx="{at}"><c:v>{value}</c:v></c:pt>'
        for at, value in ((0, "uznáno"), (2, "sporné"))
    )
    series = (
        f"<c:ser><c:dLbls>{label(0, both)}{label(1, both)}</c:dLbls>"
        f"{cache('val', 'num', 1, 2, 3)}<c:extLst><c:ext><c:datalabelsRange>"
        f"<c:dlblRangeCache>{points}</c:dlblRangeCache></c:datalabelsRange></c:ext>"
        "</c:extLst></c:ser>"
    )
    root = chart_xml(series, after=f"<c:valAx>{linked}</c:valAx>")
    assert powerpoint._chart(root, powerpoint._Budget()) == [
        "[chart; axes: v mil. Kč]",
        "|  | 1 |\n|---|---|\n| 1 | 1 (uznáno) |\n| 2 | 2 |\n| 3 | 3 (sporné) |",
    ]


def test_a_category_without_a_name_gets_no_number():
    names = (
        '<c:cat><c:strCache><c:pt idx="0"><c:v>2023</c:v></c:pt></c:strCache></c:cat>'
    )
    root = chart_xml(f"<c:ser>{names}{cache('val', 'num', 5, 6)}</c:ser>")
    table_ = powerpoint._chart(root, powerpoint._Budget())[1]
    assert table_.endswith("| 2023 | 5 |\n|  | 6 |")


def test_bubbles_and_formats_of_single_points():
    y = '<c:yVal><c:numCache><c:pt idx="0" formatCode="0%"><c:v>0.5</c:v></c:pt></c:numCache></c:yVal>'
    series = cache("xVal", "num", 3) + y + cache("bubbleSize", "num", 9)
    root = chart_xml(f"<c:ser>{cache('tx', 'str', 'A')}{series}</c:ser>")
    assert powerpoint._chart(root, powerpoint._Budget())[1].endswith("| 3 | 50% | 9 |")
    # Without its own coordinates a point is called by its position.
    root = chart_xml(f"<c:ser>{y}{cache('bubbleSize', 'num', 9)}</c:ser>")
    assert powerpoint._chart(root, powerpoint._Budget())[1].endswith("| 1 | 50% | 9 |")


@pytest.mark.parametrize(
    "work",
    [
        lambda: ooxml.clean("a" + " " * 300_000 + "b"),
        lambda: pytest.raises(ValueError, powerpoint.exact_number, "1" * 300_000 + "x"),
    ],
)
def test_long_runs_of_one_character(work):
    start = time.monotonic()
    work()
    assert time.monotonic() - start < 5  # it was hours


def test_a_style_is_looked_up_once_for_all_paragraphs():
    style = ooxml.ET.fromstring(
        "<s>" + "<x/>" * 100_000 + "<lvl1pPr><buChar/></lvl1pPr></s>"
    )
    body = ooxml.ET.fromstring("<b>" + "<p><r><t>x</t></r></p>" * 20_000 + "</b>")
    start = time.monotonic()
    lines = powerpoint._lines(body, [powerpoint._style(style)])
    assert lines == ["- x"] * 20_000
    assert time.monotonic() - start < 10


def test_formatted_values_count_before_they_pile_up(monkeypatch):
    monkeypatch.setattr(powerpoint, "_MAX_CHARS", 10_000)
    series = cache("val", "num", *range(100), code="0&quot;" + "x" * 900 + "&quot;")
    with pytest.raises(PowerPointError, match="too large"):
        powerpoint._points(chart_xml(series).find(".//{c}val"), powerpoint._Budget())


def test_one_slide_shown_without_end(load, monkeypatch):
    monkeypatch.setattr(ooxml.Budget, "parts", 500)

    def repeat(name, content):
        if name == "ppt/presentation.xml":
            start = content.index(b"<p:sldId ")
            one = content[start : content.index(b"/>", start) + 2]
            content = content.replace(one, one * 1000)
        return content

    with pytest.raises(PowerPointError, match="too large"):
        load(edited(deck(("A", "b")), repeat))


def test_large_charts_take_no_more_than_their_share_of_time():
    names = chart_xml(
        f"<c:ser>{cache('cat', 'str', *range(40_000))}{cache('val', 'num', 1)}</c:ser>"
    )
    level = '<c:lvl><c:pt idx="0"><c:v/></c:pt></c:lvl>'
    first = "".join(f'<c:pt idx="{n}"><c:v/></c:pt>' for n in range(20_000))
    levels = chart_xml(
        f"<c:ser><c:cat><c:lvl>{first}</c:lvl>{level * 20_000}</c:cat></c:ser>"
    )
    start = time.monotonic()
    powerpoint._chart(names, powerpoint._Budget())
    with pytest.raises(PowerPointError, match="too large"):
        powerpoint._chart(levels, powerpoint._Budget())
    assert time.monotonic() - start < 10  # it was minutes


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


@pytest.mark.parametrize("inches, noted", [(1, False), (7, True)])
def test_a_large_picture_beside_a_text_is_noted(text, new, inches, noted):
    from PIL import Image

    picture = io.BytesIO()
    Image.new("RGB", (9, 9)).save(picture, "PNG")
    presentation, slide = new()
    box(slide, "Příloha č. 1")
    slide.shapes.add_picture(picture, 0, 0, Inches(inches), Inches(inches))
    assert ("[a picture on this slide is not read]" in text(presentation)) is noted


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


def test_a_row_longer_than_a_chunk_goes_on_in_its_own_column(load, new):
    presentation, slide = new()
    long = "slovo " * 700
    rows = [["Věc", "Žalobce", "Žalovaný"], ["Pokuta", f"{long}a|b", "nabízí 5 000 Kč"]]
    table(slide, rows)
    chunks = load(presentation, raw_text=False)
    assert len(chunks) > 3
    for number, chunk in enumerate(chunks):
        header, _, *body = chunk.page_content.split("\n\n")[1].split("\n")
        assert header == "| Věc | Žalobce | Žalovaný |"
        for line in body:
            cells = [cell.strip() for cell in powerpoint._BAR.split(line)]
            assert cells[1] == "Pokuta"
            assert "slovo" not in "".join(cells[3:])
            assert "nabízí" not in "".join(cells[:3])
    whole = stored_and_joined(chunks)
    assert f"| Pokuta | {long}a\\|b | nabízí 5 000 Kč |" in whole


def test_the_whole_text_from_stored_chunks(load):
    chunks = load(deck(("A", "x " * 2000), ("B", "y")), raw_text=False)
    for chunk in chunks:
        chunk.metadata["page"] -= 1  # as /embed stores them
    whole = process_documents(chunks)
    assert whole.count("## Slide 1: A") == 1 and whole.count("# PAGE 1\n") == 1
    assert "# PAGE 2\n\n## Slide 2: B\n\n- y" in whole
    assert whole.partition("# PAGE")[2].count("x") == 2000


@pytest.mark.parametrize("length", [100, 240, 1230, 1240, 5000])
@pytest.mark.parametrize("chunk_size", [100, 500, 1500])
def test_a_long_title(load, monkeypatch, length, chunk_size):
    monkeypatch.setattr(powerpoint, "CHUNK_SIZE", chunk_size)
    title = " ".join(f"{n:04}" for n in range(length // 5))
    chunks = load(deck((title, "text " * 200)), raw_text=False)
    joined = " ".join(chunk.page_content for chunk in chunks)
    assert title.split()[-1] in joined and joined.count("text") == 200
    assert len(joined) < 5 * (length + 1000)


def stored_and_joined(documents):
    chunks = _prepare_documents_sync(documents, "f1", "u1", False)
    return process_documents(chunks)


def test_joined_chunks_are_the_text_again():
    """Whatever is on the slides: nothing is lost, repeated or moved."""
    rng = random.Random(11)

    def words(most):
        count = rng.randint(1, most)
        return " ".join(rng.choice(["x", "Kč", "smlouva"]) for _ in range(count))

    for _ in range(150):
        slides = []
        for number in range(1, rng.randint(2, 5)):
            blocks = []
            for _ in range(rng.randint(0, 6)):
                kind = rng.choice(["text", "table", "notes", "bars"])
                lines = [words(rng.choice([5, 400])) for _ in range(rng.randint(1, 30))]
                if kind == "table":
                    lines = [f"| {words(9)} | {words(300)} | 1 |" for _ in lines]
                    lines.insert(1, "|---|---|---|")
                elif kind == "notes":
                    lines.insert(0, powerpoint._NOTES)
                elif kind == "bars":
                    lines = [f"| {line}" for line in lines]
                blocks.append("\n".join(lines))
            slides.append(powerpoint._Slide(number, words(20), False, blocks))
        size = powerpoint.CHUNK_SIZE - 250
        documents = []
        for slide in slides:
            for chunk in slide.chunks(size):
                assert len(chunk.text) <= size
                metadata = {"page": slide.number, "slide": slide.number, "source": "a"}
                if chunk.prefix is not None:
                    metadata.update(chunk_prefix=chunk.prefix, chunk_join=chunk.join)
                documents.append(
                    powerpoint.Document(page_content=chunk.text, metadata=metadata)
                )
        expected = "a\n" + "".join(
            f"\n# PAGE {slide.number}\n\n{slide.text()}" for slide in slides
        )
        assert stored_and_joined(documents) == expected.strip()


def test_a_table_without_a_header_is_not_repeated_in_the_whole_text(load, new):
    presentation, slide = new(TITLE_ONLY)
    slide.shapes.title.text = "Splátky"
    table(slide, [[f"Splátka {n}", "1000 Kč"] for n in range(1, 100)])
    slide.notes_slide.notes_text_frame.text = "slovo " * 600
    documents = load(presentation, raw_text=False)
    assert len(documents) > 3
    whole = stored_and_joined(documents)
    assert whole.count("| Splátka 1 |") == whole.count("[speaker notes]") == 1
    assert whole.count("1000 Kč") == 99 and whole.count("slovo") == 600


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


@pytest.mark.parametrize(
    "part, old, new",
    [
        ("ppt/presentation.xml", b'<p:sldSz cx="', b'<p:sldSz cx="' + b"9" * 400),
        (
            "ppt/slides/slide1.xml",
            b"<a:p>",
            b'<a:p><a:pPr><a:buAutoNum startAt="' + b"9" * 4300 + b'"/></a:pPr>',
        ),
    ],
)
def test_absurd_numbers_do_not_stop_the_reader(load, part, old, new):
    data = edited(
        deck(("A", "b\nc")), lambda n, c: c.replace(old, new) if n == part else c
    )
    assert "b" in load(data)[0].page_content


def test_an_unexpected_error_of_a_number_is_a_damaged_file():
    for error in (OverflowError, ValueError, ZeroDivisionError):
        with pytest.raises(PowerPointError, match="damaged"):
            with ooxml.reading(powerpoint._Budget()):
                raise error("internals")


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
        ("a.pot", ""),
        ("a.pptx", "application/pdf"),
        ("a.odp", ""),
        ("upload", PPTX),
        ("upload", "application/vnd.ms-powerpoint; charset=binary"),
    ],
)
def test_the_loader_is_chosen(name, content_type):
    loader, known, _ = get_loader(name, content_type, "/tmp/x", raw_text=True)
    assert isinstance(loader, PowerPointLoader)
    assert loader.raw_text and known
