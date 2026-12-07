# SPDX-FileCopyrightText: The Docling Contributors
# SPDX-License-Identifier: MIT

"""Regression tests for DOCX hyperlinks stored as HYPERLINK fields.

Word stores a link as a ``w:hyperlink`` element or as a ``HYPERLINK`` field
(``w:fldSimple`` or a complex ``w:fldChar`` field). The field forms must keep
the target on the displayed result. Other fields must stay plain text.
"""

from pathlib import Path

import pytest
from docling_core.types.doc import TextItem
from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from lxml import etree

from docling.backend.msword_backend import MsWordDocumentBackend
from docling.datamodel.base_models import InputFormat
from docling.datamodel.document import DoclingDocument, InputDocument

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = f'xmlns:w="{_W_NS}"'
_URL = "https://example.com/guide"


def _convert(document: Document, tmp_path: Path) -> DoclingDocument:
    path = tmp_path / "hyperlink-fields.docx"
    document.save(str(path))
    in_doc = InputDocument(
        path_or_stream=path, format=InputFormat.DOCX, backend=MsWordDocumentBackend
    )
    return in_doc._backend.convert()


def _run_xml(inner: str, *, vanish: bool = False) -> str:
    props = "<w:rPr><w:vanish/></w:rPr>" if vanish else ""
    return f"<w:r {_W}>{props}{inner}</w:r>"


def _append_xml(paragraph: Paragraph, parts: list[str]) -> None:
    for part in parts:
        paragraph._p.append(parse_xml(part))


def _complex_field(
    instruction: str, result_xml: list[str], *, vanish_code: bool = False
) -> list[str]:
    return [
        _run_xml('<w:fldChar w:fldCharType="begin"/>', vanish=vanish_code),
        _run_xml(
            f'<w:instrText xml:space="preserve">{instruction}</w:instrText>',
            vanish=vanish_code,
        ),
        _run_xml('<w:fldChar w:fldCharType="separate"/>', vanish=vanish_code),
        *result_xml,
        _run_xml('<w:fldChar w:fldCharType="end"/>', vanish=vanish_code),
    ]


def _fld_simple(instruction: str, inner: str) -> str:
    escaped = (
        instruction.replace("&", "&amp;").replace("<", "&lt;").replace('"', "&quot;")
    )
    return f'<w:fldSimple {_W} w:instr="{escaped}">{inner}</w:fldSimple>'


def _text_links(doc: DoclingDocument) -> list[tuple[str, str | None]]:
    return [
        (item.text, None if item.hyperlink is None else str(item.hyperlink))
        for item in doc.texts
        if isinstance(item, TextItem)
    ]


def test_hyperlink_fields_keep_the_target(tmp_path: Path):
    """A complex field and a ``w:fldSimple`` keep the same target as ``w:hyperlink``.

    This is the report in https://github.com/docling-project/docling/issues/5815.
    """
    document = Document()

    paragraph = document.add_paragraph("A: ")
    link = etree.SubElement(paragraph._p, qn("w:hyperlink"))
    link.set(qn("r:id"), document.part.relate_to(_URL, RT.HYPERLINK, is_external=True))
    run = etree.SubElement(link, qn("w:r"))
    etree.SubElement(run, qn("w:t")).text = "element link"

    paragraph = document.add_paragraph("B: ")
    _append_xml(
        paragraph,
        _complex_field(
            f' HYPERLINK "{_URL}" ',
            [_run_xml("<w:t>complex field link</w:t>")],
        ),
    )

    paragraph = document.add_paragraph("C: ")
    _append_xml(
        paragraph,
        [
            _fld_simple(
                f' HYPERLINK "{_URL}" ',
                "<w:r><w:rPr><w:b/></w:rPr><w:t>simple field link</w:t></w:r>",
            )
        ],
    )

    doc = _convert(document, tmp_path)

    assert _text_links(doc) == [
        ("A: ", None),
        ("element link", _URL),
        ("B: ", None),
        ("complex field link", _URL),
        ("C: ", None),
        ("simple field link", _URL),
    ]
    simple = next(item for item in doc.texts if item.text == "simple field link")
    assert simple.formatting is not None and simple.formatting.bold is True
    assert doc.export_to_markdown() == (
        f"A: [element link]({_URL})\n\n"
        f"B: [complex field link]({_URL})\n\n"
        f"C: [**simple field link**]({_URL})"
    )


def test_hyperlink_field_instruction_variants(tmp_path: Path):
    """The quoted target, a ``\\l`` anchor, and a bare anchor become the link.

    A ``\\o`` tooltip does not. The instruction and the result may span runs.
    Text around the field stays plain. A nested field keeps the outer target,
    and a nested HYPERLINK field keeps its own target.
    """
    document = Document()

    paragraph = document.add_paragraph()
    _append_xml(
        paragraph,
        [
            _fld_simple(
                f' HYPERLINK "{_URL}" \\l "section" ',
                "<w:r><w:t>anchor</w:t></w:r>",
            )
        ],
    )
    paragraph = document.add_paragraph()
    _append_xml(
        paragraph,
        [
            _fld_simple(
                ' HYPERLINK "mailto:a@b.com" ',
                "<w:r><w:t>mail</w:t></w:r>",
            )
        ],
    )
    paragraph = document.add_paragraph()
    _append_xml(
        paragraph,
        [
            _fld_simple(
                ' HYPERLINK "manual.docx" \\l "Installation" ',
                "<w:r><w:t>file</w:t></w:r>",
            )
        ],
    )
    paragraph = document.add_paragraph()
    _append_xml(
        paragraph,
        [
            _fld_simple(
                ' HYPERLINK \\l "bookmark" ',
                "<w:r><w:t>inside</w:t></w:r>",
            )
        ],
    )
    paragraph = document.add_paragraph()
    _append_xml(
        paragraph,
        [
            _fld_simple(
                f' HYPERLINK "{_URL}" \\o "Click me" \\n ',
                "<w:r><w:t>tip</w:t></w:r>",
            )
        ],
    )

    paragraph = document.add_paragraph("Before ")
    _append_xml(
        paragraph,
        [
            _run_xml('<w:fldChar w:fldCharType="begin"/>'),
            _run_xml('<w:instrText xml:space="preserve"> HYPERLINK "</w:instrText>'),
            _run_xml(f"<w:instrText>{_URL}</w:instrText>"),
            _run_xml(
                '<w:instrText xml:space="preserve">" \\l "section" </w:instrText>'
            ),
            _run_xml('<w:fldChar w:fldCharType="separate"/>'),
            _run_xml("<w:rPr><w:b/></w:rPr><w:t>Bold</w:t>"),
            _run_xml("<w:t> tail</w:t>"),
            _run_xml('<w:fldChar w:fldCharType="end"/>'),
        ],
    )
    paragraph.add_run(" after")

    paragraph = document.add_paragraph("Go ")
    _append_xml(
        paragraph,
        [
            _run_xml('<w:fldChar w:fldCharType="begin"/>'),
            _run_xml(
                f'<w:instrText xml:space="preserve"> HYPERLINK "{_URL}" </w:instrText>'
            ),
            _run_xml('<w:fldChar w:fldCharType="separate"/>'),
            _run_xml("<w:t>see </w:t>"),
            _run_xml('<w:fldChar w:fldCharType="begin"/>'),
            _run_xml('<w:instrText xml:space="preserve"> DATE </w:instrText>'),
            _run_xml('<w:fldChar w:fldCharType="separate"/>'),
            _run_xml("<w:t>today</w:t>"),
            _run_xml('<w:fldChar w:fldCharType="end"/>'),
            _run_xml("<w:t> now</w:t>"),
            _run_xml('<w:fldChar w:fldCharType="end"/>'),
        ],
    )

    other = "https://example.com/other"
    paragraph = document.add_paragraph()
    _append_xml(
        paragraph,
        [
            _run_xml('<w:fldChar w:fldCharType="begin"/>'),
            _run_xml(
                f'<w:instrText xml:space="preserve"> HYPERLINK "{_URL}" </w:instrText>'
            ),
            _run_xml('<w:fldChar w:fldCharType="separate"/>'),
            _run_xml("<w:t>outer </w:t>"),
            _run_xml('<w:fldChar w:fldCharType="begin"/>'),
            _run_xml(
                f'<w:instrText xml:space="preserve"> HYPERLINK "{other}" </w:instrText>'
            ),
            _run_xml('<w:fldChar w:fldCharType="separate"/>'),
            _run_xml("<w:t>inner</w:t>"),
            _run_xml('<w:fldChar w:fldCharType="end"/>'),
            _run_xml("<w:t> tail</w:t>"),
            _run_xml('<w:fldChar w:fldCharType="end"/>'),
        ],
    )

    doc = _convert(document, tmp_path)
    links = _text_links(doc)

    assert links[:5] == [
        ("anchor", f"{_URL}#section"),
        ("mail", "mailto:a@b.com"),
        ("file", "manual.docx#Installation"),
        ("inside", "#bookmark"),
        ("tip", _URL),
    ]
    assert ("Before ", None) in links
    assert ("Bold", f"{_URL}#section") in links
    assert (" tail", f"{_URL}#section") in links
    assert (" after", None) in links
    bold = next(item for item in doc.texts if item.text == "Bold")
    assert bold.formatting is not None and bold.formatting.bold is True
    assert ("Go ", None) in links
    assert ("see today now", _URL) in links
    assert ("outer ", _URL) in links
    assert ("inner", other) in links
    assert (" tail", _URL) in links


def test_hyperlink_field_in_wrappers_and_hidden_field_code(tmp_path: Path):
    """The result can sit in a wrapper. Vanished field code still yields the target.

    Word hides the field code with ``w:vanish`` and shows the result. A hidden
    result stays hidden.
    """
    document = Document()

    paragraph = document.add_paragraph("Inserted ")
    _append_xml(
        paragraph,
        [
            f'<w:ins {_W} w:id="1" w:author="Reviewer">'
            + _fld_simple(
                f' HYPERLINK "{_URL}" ',
                "<w:r><w:t>link</w:t></w:r>",
            )
            + "</w:ins>"
        ],
    )

    paragraph = document.add_paragraph("Control ")
    _append_xml(
        paragraph,
        _complex_field(
            f' HYPERLINK "{_URL}" ',
            [
                f"<w:sdt {_W}><w:sdtContent>"
                "<w:r><w:t>controlled</w:t></w:r>"
                "</w:sdtContent></w:sdt>"
            ],
        ),
    )

    paragraph = document.add_paragraph("Code ")
    _append_xml(
        paragraph,
        _complex_field(
            f' HYPERLINK "{_URL}" ',
            [_run_xml("<w:t>visible link</w:t>")],
            vanish_code=True,
        ),
    )

    paragraph = document.add_paragraph()
    _append_xml(
        paragraph,
        _complex_field(
            f' HYPERLINK "{_URL}" ',
            [_run_xml("<w:t>secret</w:t>", vanish=True)],
            vanish_code=True,
        ),
    )
    paragraph.add_run("Shown end.")

    doc = _convert(document, tmp_path)
    links = _text_links(doc)

    assert ("link", _URL) in links
    assert ("controlled", _URL) in links
    assert ("visible link", _URL) in links
    assert "secret" not in {text for text, _target in links}
    assert "secret" not in doc.export_to_markdown()
    assert "Shown end." in doc.export_to_markdown()


def test_non_hyperlink_fields_stay_plain_text(tmp_path: Path):
    """MERGEFIELD and DATE keep their displayed text and no target.

    The displayed words may contain the letters HYPERLINK. That text is not
    an instruction.
    """
    document = Document()

    paragraph = document.add_paragraph("Customer: ")
    _append_xml(
        paragraph,
        [
            _fld_simple(
                " MERGEFIELD Customer ",
                "<w:r><w:t>HYPERLINK not a link</w:t></w:r>",
            )
        ],
    )

    paragraph = document.add_paragraph("Name: ")
    _append_xml(
        paragraph,
        _complex_field(" MERGEFIELD Name ", [_run_xml("<w:t>Jane</w:t>")]),
    )

    paragraph = document.add_paragraph("Before ")
    _append_xml(
        paragraph,
        _complex_field(
            " DATE ",
            [_run_xml("<w:t>2024</w:t>"), _run_xml("<w:t>-01</w:t>")],
        ),
    )
    paragraph.add_run(" after")

    doc = _convert(document, tmp_path)

    assert _text_links(doc) == [
        ("Customer: HYPERLINK not a link", None),
        ("Name: Jane", None),
        ("Before 2024-01 after", None),
    ]
    assert doc.export_to_markdown() == (
        "Customer: HYPERLINK not a link\n\nName: Jane\n\nBefore 2024-01 after"
    )


def test_malformed_hyperlink_field_keeps_text(tmp_path: Path):
    """A HYPERLINK field whose address is not a URL does not abort conversion."""
    document = Document()
    paragraph = document.add_paragraph("Before ")
    _append_xml(
        paragraph,
        _complex_field(
            ' HYPERLINK "http://bad host/x" ',
            [_run_xml("<w:t>click me</w:t>")],
        ),
    )
    document.add_paragraph("After link.")

    doc = _convert(document, tmp_path)
    markdown = doc.export_to_markdown()

    assert "click me" in markdown
    assert "Before" in markdown
    assert "After link." in markdown
    assert "bad host" not in markdown
    assert [target for _text, target in _text_links(doc) if target is not None] == []


@pytest.mark.parametrize(
    ("instruction", "expected"),
    [
        (' HYPERLINK "https://example.com/guide" ', "https://example.com/guide"),
        ('HYPERLINK "https://example.com/guide"', "https://example.com/guide"),
        ('hyperlink "https://example.com/guide"', "https://example.com/guide"),
        (
            ' HYPERLINK "https://example.com/guide" \\l "section" ',
            "https://example.com/guide#section",
        ),
        (
            ' HYPERLINK "manual.docx" \\l "Installation" ',
            "manual.docx#Installation",
        ),
        (' HYPERLINK \\l "bookmark" ', "#bookmark"),
        (' HYPERLINK "mailto:a@b.com" ', "mailto:a@b.com"),
        (
            ' HYPERLINK "https://example.com/guide" \\o "Click" \\n ',
            "https://example.com/guide",
        ),
        (" MERGEFIELD Customer ", None),
        (" DATE ", None),
        (' HYPERLINKED "https://example.com" ', None),
        (' QUOTE "HYPERLINK" ', None),
        (' HYPERLINK "https://example.com/a\\"b" ', 'https://example.com/a"b'),
        (' HYPERLINK "https://example.com', "https://example.com"),
        ("", None),
        (
            ' HYPERLINK "https://example.com/guide" \\l section',
            "https://example.com/guide#section",
        ),
    ],
)
def test_parse_hyperlink_field_instruction(
    instruction: str, expected: str | None
) -> None:
    """The instruction parser reads a HYPERLINK field and ignores other fields."""
    from docling.backend.msword_backend import _parse_hyperlink_field_instruction

    assert _parse_hyperlink_field_instruction(instruction) == expected
