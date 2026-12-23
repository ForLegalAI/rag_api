"""Reading .odt: nothing lost, changes in order, hostile files bounded."""

import os
import re
import subprocess
import time
import zipfile
from collections import Counter

import pypandoc
import pytest

from app.utils import odt as odt_module
from app.utils.document_loader import get_loader
from app.utils.odt import OdtError, OdtLoader
from tests.utils.odt_fixtures import (
    CHANGES,
    CONSTRUCTS,
    LIST_CHANGES,
    MEDIA_TYPE,
    STYLES,
    changes,
    content,
    odt,
    p,
    pack,
    region,
    table,
)


def _pandoc_available() -> bool:
    try:
        pypandoc.get_pandoc_path()
        return True
    except OSError:
        return False


pytestmark = pytest.mark.skipif(
    not _pandoc_available(), reason="pandoc binary not available"
)

DAMAGED = "is damaged"
TOO_COMPLEX = "too large or too complex"

START, END, POINT = (
    f'<text:{name} text:change-id="c1"/>'
    for name in ("change-start", "change-end", "change")
)


@pytest.fixture
def read(tmp_path):
    """Read an .odt given as bytes or as a path."""

    def _read(source, mode="all", raw_text=True, **options):
        path = source
        if isinstance(source, bytes):
            path = tmp_path / "file.odt"
            path.write_bytes(source)
        loader = OdtLoader(str(path), raw_text=raw_text, track_changes=mode, **options)
        (document,) = loader.load()
        assert document.metadata == {"source": str(path)}
        # Newer pandoc writes "- x" where older ones write "-   x".
        return re.sub(r"(?m)^( *)- +", r"\1-   ", document.page_content)

    return _read


def paragraphs(text):
    """Blocks of the output, change marks shortened to -x- and +x+."""
    marked = r"\[((?:[^\[\]\\]|\\.)*)\]\{\.%s [^}]*\}"
    text = re.sub(marked % "deletion", r"-\1-", text)
    text = re.sub(marked % "insertion", r"+\1+", text)
    return [block for block in text.split("\n\n") if block]


# --- nothing is lost --------------------------------------------------------------
def words_of(path):
    """Every word of the document's body, tracked deletions and comments too."""
    root = odt_module._parse(zipfile.ZipFile(path).read("content.xml"))
    left_out = {
        odt_module._TEXT + "note-citation",
        odt_module._TEXT + "table-of-content-source",
        odt_module._OFFICE + "change-info",
        odt_module._DC + "creator",
        odt_module._DC + "date",
    }
    parts = []

    def walk(e):
        if e.tag in left_out:
            return
        # The mark of a change stands between two words, too.
        block = e.tag in (odt_module._P, odt_module._H) or e.tag.startswith(
            odt_module._TEXT + "change"
        )
        parts.append(" " if block else "")
        parts.append(e.text or "")
        for child in e:
            walk(child)
            parts.append(child.tail or "")
        parts.append(" " if block else "")

    walk(root.find(f"{odt_module._OFFICE}body"))
    return Counter(re.findall(r"\w+", "".join(parts)))


@pytest.mark.parametrize(
    "path", [CONSTRUCTS, CHANGES, LIST_CHANGES], ids=lambda path: path.stem
)
def test_every_word_of_a_libreoffice_file_is_read(read, path):
    source = words_of(path)
    assert sum(source.values()) > 40
    # Counted, so a lost word that also stands elsewhere shows.
    assert source - Counter(re.findall(r"\w+", read(path))) == Counter()


def test_constructs_saved_by_libreoffice(read):
    text = read(CONSTRUCTS)
    assert text.startswith(
        "[Header] DŮVĚRNÉ, sp. zn. 1 C 2/2026\n\nRazítko podatelny\n\n"
    )
    assert "NEPOUŽITÉ" not in text  # the header of a page style nothing uses
    assert "[Footer]" not in text  # only a page number
    assert "\n# Vyjádření žalovaného\n" in text  # no bookmark anchor
    assert "Příliš žluťoučký kůň, **tučně** a *kurzívou*, dne " in text
    assert re.search(r", dne \d+/\d+/\d+\.", text)  # a date field
    assert (
        "poznámkou[^1] a rámečkem.\n\nText v rámečku\n\nTvar:\n\nText ve tvaru" in text
    )
    assert text.endswith("[^1]: Text pod čarou.")
    assert "\n\nText v oddílu\n\n" in text
    assert "| Splátka       | Datum | Částka   |\n|--" in text  # the header row
    # The amount stays in its column after a merged and after an empty cell.
    assert (
        "| celkem za rok |       | 1 000 Kč |\n| první         |       | 500 Kč   |"
        in text
    )
    assert "vnitřní buňka" in text
    assert "Obsah dokumentu" in text and "Šablona" not in text


def test_lists_keep_the_documents_numbers(read):
    text = read(CONSTRUCTS)
    assert (
        "1.  článek jedna\n2.  článek dva\n    a.  písmeno první\n    b.  písmeno druhé\n\n"
        "Vložený odstavec\n\n3.  článek tři\n\nDalší odstavec\n\n7.  článek sedm\n\n"
        "-   odrážka\n"
    ) in text


L1 = (
    '<text:list-style style:name="L1">'
    '<text:list-level-style-number text:level="1" style:num-format="1"/>'
    '<text:list-level-style-number text:level="2" style:num-format="1"/></text:list-style>'
)


def items(*texts, attributes=""):
    return '<text:list text:style-name="L1" {}>{}</text:list>'.format(
        attributes, "".join(f"<text:list-item>{t}</text:list-item>" for t in texts)
    )


def test_a_list_that_goes_on_directly_is_one_list(read):
    body = items(p("a"), p("b")) + items(
        p("c"), attributes='text:continue-numbering="true"'
    )
    assert read(odt(body, L1)) == "1.  a\n2.  b\n3.  c"


def test_a_sublist_that_goes_on_keeps_its_number_and_place(read):
    sublist = "<text:list>{}</text:list>".format
    item = "<text:list-item>{}</text:list-item>".format
    body = (
        items(p("a") + sublist(item(p("a1"))))
        + items(sublist(item(p("a2"))), attributes='text:continue-numbering="true"')
        + items(p("b"), attributes='text:continue-numbering="true"')
    )
    assert read(odt(body, L1)) == "1.  a\n    1.  a1\n    2.  a2\n2.  b"


def test_what_continues_an_unknown_number_is_unknown_too(read):
    gone = 'xml:id="l1" text:continue-list="gone"'
    body = (
        items(p("a"), attributes=gone)
        + p("mid")
        + items(p("b"), attributes='text:continue-list="l1"')
    )
    assert read(odt(body, L1)) == "-   a\n\nmid\n\n-   b"


def test_a_skipped_level_counts_as_libreoffice_counts_it(read):
    inner = f"<text:list><text:list-item>{p('a')}</text:list-item></text:list>"
    assert read(odt(items(inner, p("b")), L1)) == "-   1.  a\n\n2.  b"


def test_a_list_restarted_inside_an_item_leaves_no_html(read):
    inner = (
        f"<text:list><text:list-item>{p('a')}</text:list-item>"
        f'<text:list-item text:start-value="7">{p("g")}</text:list-item></text:list>'
    )
    assert read(odt(items(p("x") + inner), L1)) == "1.  x\n    1.  a\n\n    7.  g"


def test_letters_after_z_are_not_written_wrongly(read):
    style = L1.replace('style:num-format="1"', 'style:num-format="a"')
    lines = read(odt(items(*[p("x")] * 28), style)).split("\n")
    assert lines[25] == "z.  x"
    assert "a.  x" not in lines[1:]


def test_two_separate_lists_leave_no_html_between_them(read):
    text = read(odt(items(p("a")) + items(p("b")), L1))
    assert text == "1.  a\n\n1.  b"


def test_a_number_that_is_not_known_becomes_a_bullet(read):
    body = items(p("a"), attributes='text:continue-list="gone"')
    assert read(odt(body, L1)) == "-   a"
    assert read(odt(items(p("a")))) == "-   a"  # no such list style


@pytest.mark.parametrize(
    "body, expected",
    [
        (p("a <text:author-name>Eva</text:author-name>, b"), "a Eva, b"),
        (p("a<text:s/>b<text:tab/>c"), "a b c"),
        (p("a <text:unknown-field>x</text:unknown-field>"), "a x"),
        (p("a<foreign:x xmlns:foreign='urn:x'>b</foreign:x>c"), "a b c"),
        ("<text:numbered-paragraph>" + p("n") + "</text:numbered-paragraph>", "n"),
        ("<foreign:x xmlns:foreign='urn:x'>stray</foreign:x>", "stray"),
        (p("a<draw:frame><draw:image/><svg:title>alt</svg:title></draw:frame>"), "a"),
        (
            p(
                "a<draw:custom-shape><text:list><text:list-item><text:p>b</text:p>"
                "</text:list-item></text:list></draw:custom-shape>"
            ),
            "a\n\n-   b",
        ),
        (
            table(["x"], attributes='table:number-columns-repeated="2"'),
            "|     |     |\n|-----|-----|\n| x   | x   |",
        ),
    ],
)
def test_single_constructs(read, body, expected):
    assert read(odt(body)) == expected


def test_a_text_box_in_a_table_stays_in_its_cell(read):
    box = "<draw:frame><draw:text-box>" + p("box") + "</draw:text-box></draw:frame>"
    text = read(odt(table([p("cell" + box), p("next")])))
    assert text.index("cell") < text.index("box") < text.index("next")


def test_a_note_inside_a_note_is_kept(read):
    note = "<text:note><text:note-body>{}</text:note-body></text:note>".format
    text = read(odt(p("a" + note(p("outer" + note(p("inner")))))))
    assert text == "a[^1]\n\n[^1]: outer\n\n    inner"


def test_the_table_of_contents_can_be_dropped(read):
    assert "Obsah dokumentu" not in read(CONSTRUCTS, drop_toc=True)


def test_text_that_looks_like_markup_stays_text(read):
    text = read(odt(p("&lt;script&gt;x&lt;/script&gt; *a* [b] | &lt;/p&gt;")))
    assert text == r"\<script\>x\</script\> \*a\* \[b\] \| \</p\>"


@pytest.mark.parametrize(
    "properties, expected",
    [
        ('style:text-position="super 58%"', "m^2^"),
        ('style:text-position="-33% 58%"', "m~2~"),
        ('style:text-position="0% 100%"', "m2"),
        ('style:text-line-through-style="solid"', "m~~2~~"),
        ('style:text-line-through-style="none"', "m2"),
        ('fo:font-weight="bold" fo:font-style="italic"', "m***2***"),
    ],
)
def test_formats_that_change_the_meaning(read, properties, expected):
    style = (
        '<style:style style:name="T1" style:family="text">'
        f"<style:text-properties {properties}/></style:style>"
    )
    body = p('m<text:span text:style-name="T1">2</text:span>')
    assert read(odt(body, style)) == expected


def test_a_number_saved_with_its_paragraph(read):
    number = "<text:number>1.1</text:number>"
    heading = f'<text:h text:outline-level="1">{number}h</text:h>'
    body = f"<text:numbered-paragraph>{number}{p('x')}</text:numbered-paragraph>"
    assert read(odt(heading + body)) == "# 1.1 h\n\n1.1 x"


# --- tracked changes --------------------------------------------------------------
def test_all_changes_in_the_documents_order(read):
    blocks = paragraphs(read(CHANGES))
    assert blocks[:12] == [
        "# Nadpis +VLOZENO V NADPISU+",
        "Prvni odstavec zustava -KONEC-PRVNIHO-",
        "-CELY SMAZANY ODSTAVEC-",
        "-ZACATEK-TRETIHO -zbytek tretiho.",
        "Pred vlozenim +VLOZ-KONEC-A+",
        "+CELY VLOZENY ODSTAVEC+",
        "+VLOZ-ZACATEK-C +po vlozeni.",
        "Pred tabulkou",
        blocks[8],
        "po tabulce.",
        "-SMAZANY NADPIS-",
        "Odstavec po smazanem nadpisu, FORMATOVANO a "
        r"-mazano \*hvezdy\* a \[zavorky\] \| roura-.",
    ]
    assert "-DELTAB1-" in blocks[8] and "-DELTAB2-" in blocks[8]
    assert "+INSTAB1+" in blocks[13] and "+INSTAB2+" in blocks[13]


def test_accept_gives_the_final_text(read):
    text = read(CHANGES, mode="accept")
    assert paragraphs(text)[:5] == [
        "# Nadpis VLOZENO V NADPISU",
        "Prvni odstavec zustava zbytek tretiho.",
        "Pred vlozenim VLOZ-KONEC-A",
        "CELY VLOZENY ODSTAVEC",
        "VLOZ-ZACATEK-C po vlozeni.",
    ]
    assert "FORMATOVANO" in text and "INSTAB1" in text
    for gone in ("SMAZANY", "DELTAB", "KOMENTAR", "BODOVY", "{."):
        assert gone not in text


def test_reject_gives_the_original_text(read):
    text = read(CHANGES, mode="reject")
    assert paragraphs(text)[:6] == [
        "# Nadpis",
        "Prvni odstavec zustava KONEC-PRVNIHO",
        "CELY SMAZANY ODSTAVEC",
        "ZACATEK-TRETIHO zbytek tretiho.",
        "Pred vlozenim po vlozeni.",
        "Pred tabulkou",
    ]
    assert "FORMATOVANO" in text and "DELTAB1" in text
    for gone in ("VLOZENO", "VLOZENY", "INSTAB", "KOMENTAR", "BODOVY", "{."):
        assert gone not in text


def test_marks_look_like_those_of_docx(read):
    text = read(CHANGES)
    assert r'[VLOZ-KONEC-A]{.insertion author="Eva \"E\" O' in text
    assert (
        '[KOMENTAR R1 KOMENTAR R2]{.comment-start id="0" author="Petr" '
        'date="2026-01-01T00:00:00"}ROZSAH-A\n\nROZSAH-B[]{.comment-end id="0"} za.'
    ) in text


@pytest.mark.parametrize(
    "mode, expected",
    [
        ("all", ["a", "-x-", "+y+", "b"]),
        ("accept", ["a", "y", "b"]),
        ("reject", ["a", "x", "b"]),
    ],
)
def test_marks_between_paragraphs(read, mode, expected):
    body = (
        changes(region("c1", "insertion"), region("c2", "deletion", deleted=p("x")))
        + p("a")
        + '<text:change text:change-id="c2"/>'
        + START
        + p("y")
        + END
        + p("b")
    )
    assert paragraphs(read(odt(body), mode=mode)) == expected


def test_a_deleted_heading_stays_a_heading(read):
    deleted = '<text:h text:outline-level="2">h</text:h><text:p/>'
    body = changes(region("c1", "deletion", deleted=deleted)) + p(POINT + "a")
    assert paragraphs(read(odt(body))) == ["## -h-", "a"]


def test_rejected_list_items_take_no_number(read):
    body = changes(region("c1", "insertion")) + items(
        p("a"), START + p("new"), END + p("b")
    )
    assert read(odt(body, L1), mode="reject") == "1.  a\n2.  b"


def test_an_insertion_that_never_ends_marks_nothing(read):
    body = changes(region("c1", "insertion")) + p("a" + START + "b") + p("c")
    assert read(odt(body)) == "ab\n\nc"
    assert read(odt(body), mode="reject") == "ab\n\nc"


def test_a_deletion_is_written_once_however_often_it_is_named(read):
    body = changes(region("c1", "deletion", deleted=p("x" * 100_000))) + p(POINT * 3000)
    assert read(odt(body)).count("x" * 100_000) == 1


def test_nested_deletions_that_name_themselves_end(read):
    body = changes(region("c1", "deletion", deleted=p("x" + POINT))) + p("a" + POINT)
    assert paragraphs(read(odt(body))) == ["a-x-"]


# --- tracked changes in numbered lists --------------------------------------------
def numbered(text):
    """The first list items of the file, without marks and blank lines."""
    text = re.sub(r"\[([^\[\]]*)\]\{\.(\w)\w+ [^}]*\}", r"\1 (\2)", text)
    # Under the narrower bullet of newer pandoc the third level stands at 6.
    text = re.sub(r"(?m)^ {6}(?=\S)", " " * 8, text)
    lines = [line for line in text.split("\n") if line.strip()]
    return lines[1 : next(i for i, line in enumerate(lines) if "čtyři jedna" in line)]


# What LibreOffice shows with all changes accepted; it was asked for each number.
ACCEPTED = """\
1.  # Článek první
    1.  Odstavec jedna jedna
        1.  písmeno a
        2.  písmeno b
Nečíslovaný text uvnitř článku.
-   2.  Odstavec jedna tři
2.  # Článek druhý
    1.  Odstavec dva jedna
    2.  NOVĚ VLOŽENÝ ODSTAVEC
    3.  Odstavec dva dva
Pouze text bez pododstavců.
3.  # Článek čtvrtý""".split(
    "\n"
)

# The document before the changes: 1.2 and clause 3 back, the new 2.2 gone.
REJECTED = """\
1.  # Článek první
    1.  Odstavec jedna jedna
    2.  Odstavec jedna dva
        1.  písmeno a
        2.  písmeno b
Nečíslovaný text uvnitř článku.
-   3.  Odstavec jedna tři
2.  # Článek druhý
    1.  Odstavec dva jedna
    2.  Odstavec dva dva
3.  # Článek třetí
Pouze text bez pododstavců.
4.  # Článek čtvrtý""".split(
    "\n"
)


def test_clause_numbers_with_changes_accepted_and_rejected(read):
    assert numbered(read(LIST_CHANGES, mode="accept")) == ACCEPTED
    assert numbered(read(LIST_CHANGES, raw_text=False)) == [
        line.replace("# ", "") for line in ACCEPTED
    ]
    assert numbered(read(LIST_CHANGES, mode="reject")) == REJECTED


def test_deleted_clauses_are_shown_without_a_number(read):
    lines = numbered(read(LIST_CHANGES))
    deleted = ["    -   Odstavec jedna dva (d)", "-   # Článek třetí (d)"]
    assert [line for line in lines if line.endswith("(d)")] == deleted
    others = [line.replace(" (i)", "") for line in lines if line not in deleted]
    assert others == ACCEPTED


@pytest.mark.parametrize(
    "mode, expected",
    [
        ("all", ["1.  one", "-   -two-", "2.  three", "mid", "3.  four"]),
        ("accept", ["1.  one", "2.  three", "mid", "3.  four"]),
        ("reject", ["1.  one", "2.  two", "3.  three", "mid", "4.  four"]),
    ],
)
def test_a_list_that_goes_by_the_id_of_a_deleted_item(read, mode, expected):
    def named(identifier, previous, *texts):
        return items(
            *texts,
            attributes=f'xml:id="{identifier}" text:continue-list="{previous}"',
        )

    deleted = named("l1", "", p("two"), "<text:p/>").replace(
        'text:continue-list=""', ""
    )
    body = (
        changes(region("c1", "deletion", deleted=deleted))
        + named("l2", "l1", p("one"), p(POINT + "three"))
        + p("mid")
        + named("l3", "l2", p("four"))
    )
    assert paragraphs(read(odt(body, L1), mode=mode).replace("\n", "\n\n")) == expected


def test_a_rejected_item_as_libreoffice_saves_it_leaves_nothing(read):
    body = changes(region("c1", "insertion")) + items(
        p("a" + START), p("new" + END), p("b")
    )
    assert read(odt(body, L1), mode="reject") == "1.  a\n2.  b"


# --- headers and footers ----------------------------------------------------------
def master(name, inner, following=""):
    return f'<style:master-page style:name="{name}" {following}>{inner}</style:master-page>'


def test_headers_of_the_page_styles_in_use(read):
    pages = (
        master(
            "First",
            f"<style:header>{p('první')}</style:header>"
            f"<style:footer>{p('Strana 4 z 10')}</style:footer>",
            'style:next-style-name="Next"',
        )
        + master(
            "Next",
            f"<style:header>{p('další')}</style:header>"
            f"<style:header-left>{p('levá')}</style:header-left>"
            f"<style:footer>{p('č. j. 5/2026')}</style:footer>"
            f"<style:footer-left style:display='false'>{p('vypnutá')}</style:footer-left>",
        )
        + master("Unused", f"<style:header>{p('nepoužitá')}</style:header>")
    )
    style = (
        '<style:style style:name="P1" style:family="paragraph" '
        'style:master-page-name="First"/>'
    )
    file = odt('<text:p text:style-name="P1">tělo</text:p>', style, pages)
    header = "[Header] první\n[Header] další\n[Header] levá\n[Footer] č. j. 5/2026"
    assert read(file) == f"{header}\n\ntělo"
    assert read(file, include_headers_footers=False) == "tělo"


def test_the_default_header_is_left_out_when_no_page_has_it(read):
    pages = master("Standard", f"<style:header>{p('výchozí')}</style:header>") + master(
        "Own", f"<style:header>{p('vlastní')}</style:header>"
    )
    style = (
        '<style:style style:name="P1" style:family="paragraph" '
        'style:master-page-name="Own"/>'
    )
    # A paragraph among the deleted ones is not the first of the document.
    body = changes(region("c1", "deletion", deleted=p("x")))
    body += '<text:p text:style-name="P1">tělo</text:p>'
    assert read(odt(body, style, pages)) == "[Header] vlastní\n\ntělo"


def test_text_deleted_from_a_header_is_not_shown_as_current(read):
    deleted = changes(region("c1", "deletion", deleted=p("staré")))
    page = master(
        "Standard", f"<style:header>{deleted}{p('nové ' + POINT)}</style:header>"
    )
    assert read(odt(p("x"), master_pages=page)) == "[Header] nové\n\nx"


# --- embedding --------------------------------------------------------------------
def test_embedding_gets_the_final_text(read):
    text = read(CONSTRUCTS, raw_text=False)
    assert text.startswith("[Header] DŮVĚRNÉ")
    for kept in (
        "Text v rámečku",
        "Splátka | Datum | Částka",
        "celkem za rok | | 1 000 Kč",
    ):
        assert kept in text
    assert "**" not in text and "   |" not in text  # no Markdown, no padding
    text = read(CHANGES, raw_text=False, mode="all")
    assert "VLOZ-KONEC-A" in text and "INSTAB1 | INSTAB2" in text
    for gone in ("SMAZANY", "DELTAB", "KOMENTAR"):
        assert gone not in text


def test_embedding_keeps_list_numbers_in_a_table(read):
    style = L1.replace(
        'text:level="2" style:num-format="1"', 'text:level="2" style:num-format="i"'
    )
    inner = f"<text:list><text:list-item>{p('b')}</text:list-item></text:list>"
    cells = table([items(p("a") + inner, attributes=""), p("c")])
    assert read(odt(cells, style), raw_text=False) == "1. a i. b | c"


# --- files that cannot be read ----------------------------------------------------
def encrypted(parts):
    return pack({"mimetype": MEDIA_TYPE, **parts})


GOOD = odt(p("text"))
BAD_FILES = {
    "not a zip": (b"nothing", DAMAGED),
    "empty": (b"", DAMAGED),
    "truncated": (GOOD[:300], DAMAGED),
    "no content": (pack({"styles.xml": STYLES}), DAMAGED),
    "bad xml": (pack({"content.xml": "<a>"}), DAMAGED),
    "utf-16": (pack({"content.xml": content(p("x")).encode("utf-16")}), DAMAGED),
    "doctype": (
        pack({"content.xml": '<!DOCTYPE a [<!ENTITY x "y">]><a>&x;</a>'}),
        DAMAGED,
    ),
    "spreadsheet": (
        pack({"content.xml": content("", kind="spreadsheet")}),
        "not an OpenDo",
    ),
    "encrypted": (
        encrypted(
            {
                "content.xml": os.urandom(200),
                "META-INF/manifest.xml": "<m><manifest:encryption-data/></m>",
            }
        ),
        "password",
    ),
    "encrypted, new layout": (
        encrypted({"encrypted-package": os.urandom(200)}),
        "password",
    ),
}


@pytest.mark.parametrize("name", BAD_FILES)
def test_unreadable_files_say_why(read, tmp_path, name):
    data, message = BAD_FILES[name]
    with pytest.raises(OdtError, match=message) as error:
        read(data)
    assert str(tmp_path) not in str(error.value)


def test_a_corrupt_stream_is_damaged(read):
    data = bytearray(odt(p("".join(chr(0x4E00 + i) for i in range(2000)))))
    start = data.index(b"content.xml") + len(b"content.xml")
    data[start + 100 : start + 400] = os.urandom(300)
    with pytest.raises(OdtError, match=DAMAGED):
        read(bytes(data))


@pytest.mark.parametrize("styles", [None, "<broken", "<a/>"])
def test_the_body_is_read_without_usable_styles(read, styles):
    parts = {"content.xml": content(p("text"))}
    if styles is not None:
        parts["styles.xml"] = styles
    assert read(pack(parts)) == "text"


# --- hostile files ----------------------------------------------------------------
def test_a_part_over_the_limit_is_refused(read):
    data = pack({"content.xml": b" " * (odt_module._MAX_PART_BYTES + 1)})
    assert len(data) < 100_000
    with pytest.raises(OdtError, match=TOO_COMPLEX):
        read(data)


@pytest.mark.parametrize(
    "opening, closing, inner",
    [
        ("<text:section>", "</text:section>", p("x")),
        ("<text:p><text:span>", "</text:span></text:p>", "x"),
        ("<text:list><text:list-item>", "</text:list-item></text:list>", p("x")),
        (
            "<table:table><table:table-row><table:table-cell>",
            "</table:table-cell></table:table-row></table:table>",
            p("x"),
        ),
        (
            "<text:p><draw:frame><draw:text-box>",
            "</draw:text-box></draw:frame></text:p>",
            "x",
        ),
    ],
    ids=["section", "span", "list", "table", "box"],
)
def test_nesting_is_read_up_to_the_limit_and_refused_past_it(
    read, opening, closing, inner
):
    per_level = opening.count("<")
    fits = (odt_module._MAX_DEPTH - 5) // per_level
    assert "x" in read(odt(opening * fits + inner + closing * fits))
    over = odt_module._MAX_DEPTH // per_level + 1
    with pytest.raises(OdtError, match=TOO_COMPLEX):
        read(odt(opening * over + inner + closing * over))
    with pytest.raises(OdtError, match=TOO_COMPLEX):
        read(odt(opening * 20_000 + inner + closing * 20_000))


def test_more_elements_than_memory_allows_are_refused(read, monkeypatch):
    monkeypatch.setattr(odt_module, "_MAX_ELEMENTS", 1000)
    with pytest.raises(OdtError, match=TOO_COMPLEX):
        read(odt(p("<text:s/>" * 1000)))


def test_a_long_author_is_not_repeated_without_limit(read, monkeypatch):
    region_ = changes(region("c1", "insertion", author="A" * 100_000))
    text = read(odt(region_ + p((START + "x" + END + "y") * 100)))
    assert text.count("A" * 200) == 100 and "A" * 201 not in text
    monkeypatch.setattr(odt_module, "_MAX_HTML_CHARS", 20_000)
    with pytest.raises(OdtError, match=TOO_COMPLEX):
        read(odt(region_ + p((START + "x" + END + "y") * 100)))


def test_many_open_insertions_take_linear_time(read):
    count = 60_000
    marks = [
        f'<text:change-{kind} text:change-id="{i}"/>'
        for kind, order in (("start", range(count)), ("end", reversed(range(count))))
        for i in order
    ]
    regions = changes(
        *(
            f'<text:changed-region text:id="{i}"><text:insertion/></text:changed-region>'
            for i in range(count)
        )
    )
    started = time.monotonic()
    assert read(odt(regions + p("".join(marks) + "x"))) == "x"
    assert time.monotonic() - started < 20  # some 30 seconds when quadratic


def test_huge_repeat_counts_are_capped(read):
    started = time.monotonic()
    assert read(odt(p('a<text:s text:c="30000000"/>b'))) == "a b"
    cells = table(["x"], attributes='table:number-columns-repeated="1000000"')
    assert read(odt(cells)).count("| x ") == odt_module._MAX_REPEAT
    assert time.monotonic() - started < 20


def test_repeats_inside_repeats_run_out_of_budget(read):
    cell = p("x")
    for _ in range(6):
        cell = table([cell], attributes='table:number-columns-repeated="64"')
    started = time.monotonic()
    with pytest.raises(OdtError, match=TOO_COMPLEX):
        read(odt(cell))
    assert time.monotonic() - started < 20


def test_pandoc_is_stopped_when_it_takes_too_long(read, monkeypatch):
    monkeypatch.setattr(odt_module, "_PANDOC_TIMEOUT_SECONDS", 0.001)
    with pytest.raises(OdtError, match=TOO_COMPLEX):
        read(GOOD)


def test_pandoc_is_stopped_when_it_takes_too_much_memory(read, monkeypatch):
    monkeypatch.setattr(odt_module, "_PANDOC_HEAP", "4m")
    with pytest.raises(OdtError, match=TOO_COMPLEX):
        read(odt(p("slovo " * 50) * 2000))


# --- pandoc missing ---------------------------------------------------------------
def test_missing_pandoc_is_named_when_first_looked_up(read, monkeypatch):
    def not_found():
        raise OSError("No pandoc was found: either install pandoc ...")

    monkeypatch.setattr(pypandoc, "get_pandoc_path", not_found)
    with pytest.raises(OSError, match="No pandoc was found"):
        read(GOOD)


def test_missing_pandoc_is_named_when_it_was_there_before(read, monkeypatch):
    monkeypatch.setattr(pypandoc, "get_pandoc_path", lambda: "/nonexistent/pandoc")
    with pytest.raises(OSError, match="No pandoc was found"):
        read(GOOD)


def test_another_pandoc_failure_is_reported_without_its_message(read, monkeypatch):
    failed = subprocess.CompletedProcess([], 64, b"", b"secret detail")
    monkeypatch.setattr(odt_module.subprocess, "run", lambda *a, **k: failed)
    with pytest.raises(OdtError, match="could not be converted") as error:
        read(GOOD)
    assert "secret" not in str(error.value)


# --- which loader -----------------------------------------------------------------
@pytest.mark.parametrize(
    "name, content_type",
    [
        ("a.odt", MEDIA_TYPE),
        ("a.ODT", ""),
        ("a.odt", "text/markdown"),
        ("a.odt", "application/pdf"),
        ("a.odt", "text/plain"),
        ("no-extension", MEDIA_TYPE + "; charset=binary"),
    ],
)
@pytest.mark.parametrize("raw_text", [True, False])
def test_odt_gets_its_loader(tmp_path, name, content_type, raw_text):
    loader, known_type, _ = get_loader(
        name, content_type, str(tmp_path / "f"), raw_text
    )
    assert isinstance(loader, OdtLoader)
    assert known_type is True
    assert loader.raw_text is raw_text


def test_a_known_extension_wins_over_the_odt_type(tmp_path):
    loader, _, _ = get_loader("a.pdf", MEDIA_TYPE, str(tmp_path / "f"))
    assert not isinstance(loader, OdtLoader)
