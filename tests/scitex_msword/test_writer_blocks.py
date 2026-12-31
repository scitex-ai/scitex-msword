#!/usr/bin/env python3
# File: tests/scitex_msword/test_writer_blocks.py

"""Tests for WordWriter template preservation, style overrides,
page breaks and rich table cells."""

from pathlib import Path

import pytest

docx = pytest.importorskip("docx", reason="python-docx not installed")

from docx.enum.style import WD_STYLE_TYPE  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Mm  # noqa: E402

from scitex_msword import save_docx  # noqa: E402

A4_WIDTH = Mm(210)
A4_HEIGHT = Mm(297)
HEADER_TEXT = "Corporate Policy Handbook"


@pytest.mark.parametrize(
    ("block", "expected"),
    [
        (
            {
                "type": "caption",
                "caption_type": "figure",
                "number": 2,
                "caption_text": "Results",
            },
            "Figure 2. Results",
        ),
        (
            {
                "type": "reference-paragraph",
                "ref_number": 3,
                "ref_text": "Sample reference",
            },
            "[3] Sample reference",
        ),
    ],
)
def test_writes_blocks_with_type_specific_text(tmp_path, block, expected):
    # Arrange
    blocks = [block]

    # Act
    doc = _save(blocks, tmp_path)

    # Assert
    assert [paragraph.text for paragraph in doc.paragraphs] == [expected]


@pytest.fixture
def styled_template(tmp_path: Path) -> Path:
    """A .docx template with A4 page, a header, a margin, custom styles,
    and placeholder body content that must be cleared."""
    doc = docx.Document()
    section = doc.sections[0]
    section.page_width = A4_WIDTH
    section.page_height = A4_HEIGHT
    section.left_margin = Mm(30)
    section.header.paragraphs[0].text = HEADER_TEXT
    doc.styles.add_style("Article", WD_STYLE_TYPE.PARAGRAPH)
    doc.styles.add_style("Policy Table", WD_STYLE_TYPE.TABLE)
    doc.add_paragraph("Placeholder body that must be removed")
    path = tmp_path / "template.docx"
    doc.save(str(path))
    return path


def _save(blocks, tmp_path: Path, template: Path | None = None):
    """Save blocks via the public API and reopen the result."""
    out = tmp_path / "out.docx"
    save_docx({"blocks": blocks}, out, profile="generic", template_path=template)
    return docx.Document(str(out))


class TestTemplateSectionPreserved:
    def test_template_page_size_is_kept_as_a4(self, styled_template, tmp_path):
        # Arrange
        blocks = [{"type": "paragraph", "text": "Body"}]
        # Act
        section = _save(blocks, tmp_path, styled_template).sections[0]
        # Assert
        # (Word stores lengths in twips, so compare in whole millimetres.)
        size_mm = (round(section.page_width.mm), round(section.page_height.mm))
        assert size_mm == (210, 297)

    def test_template_left_margin_is_kept(self, styled_template, tmp_path):
        # Arrange
        blocks = [{"type": "paragraph", "text": "Body"}]
        # Act
        section = _save(blocks, tmp_path, styled_template).sections[0]
        # Assert
        assert round(section.left_margin.mm) == 30

    def test_template_header_text_is_kept(self, styled_template, tmp_path):
        # Arrange
        blocks = [{"type": "paragraph", "text": "Body"}]
        # Act
        header = _save(blocks, tmp_path, styled_template).sections[0].header
        # Assert
        assert header.paragraphs[0].text == HEADER_TEXT

    def test_template_placeholder_body_is_cleared(self, styled_template, tmp_path):
        # Arrange
        blocks = [{"type": "paragraph", "text": "Body"}]
        # Act
        doc = _save(blocks, tmp_path, styled_template)
        # Assert
        assert [p.text for p in doc.paragraphs] == ["Body"]

    def test_template_section_properties_remain_last_body_child(
        self, styled_template, tmp_path
    ):
        # Arrange
        blocks = [{"type": "paragraph", "text": "Body"}]
        # Act
        body = _save(blocks, tmp_path, styled_template).element.body
        # Assert
        assert body[-1].tag == qn("w:sectPr")


class TestStyleOverride:
    @pytest.mark.parametrize("btype", ["paragraph", "heading", "list-item", "caption"])
    def test_block_style_override_applies_existing_style(
        self, btype, styled_template, tmp_path
    ):
        # Arrange
        block = {"type": btype, "level": 1, "text": "x", "style": "Article"}
        # Act
        doc = _save([block], tmp_path, styled_template)
        # Assert
        assert doc.paragraphs[0].style.name == "Article"

    @pytest.mark.parametrize("btype", ["paragraph", "heading", "list-item", "caption"])
    def test_block_style_override_missing_style_raises_value_error(
        self, btype, tmp_path
    ):
        # Arrange
        block = {"type": btype, "text": "x", "style": "No Such Style"}
        # Act
        # Assert
        with pytest.raises(ValueError, match="No Such Style"):
            _save([block], tmp_path)

    def test_paragraph_with_table_style_raises_value_error(
        self, styled_template, tmp_path
    ):
        # Arrange
        block = {"type": "paragraph", "text": "x", "style": "Policy Table"}
        # Act
        # Assert
        with pytest.raises(ValueError, match="Policy Table"):
            _save([block], tmp_path, styled_template)

    def test_paragraph_without_style_key_uses_profile_normal(self, tmp_path):
        # Arrange
        block = {"type": "paragraph", "text": "x"}
        # Act
        doc = _save([block], tmp_path)
        # Assert
        assert doc.paragraphs[0].style.name == "Normal"


class TestHeadingRuns:
    @pytest.fixture
    def heading(self, tmp_path):
        block = {
            "type": "heading",
            "level": 1,
            "runs": [{"text": "Art. 1 "}, {"text": "Scope", "italic": True}],
        }
        return _save([block], tmp_path).paragraphs[0]

    def test_heading_runs_concatenate_into_text(self, heading):
        # Arrange
        expected = "Art. 1 Scope"
        # Act
        actual = heading.text
        # Assert
        assert actual == expected

    def test_heading_runs_keep_heading_style(self, heading):
        # Arrange
        expected = "Heading 1"
        # Act
        actual = heading.style.name
        # Assert
        assert actual == expected

    def test_heading_runs_keep_run_formatting(self, heading):
        # Arrange
        expected = [None, True]
        # Act
        actual = [r.italic for r in heading.runs]
        # Assert
        assert actual == expected


class TestPageBreak:
    BLOCKS = [
        {"type": "paragraph", "text": "Before"},
        {"type": "page-break"},
        {"type": "paragraph", "text": "After"},
    ]

    def test_page_break_block_emits_w_br_of_type_page(self, tmp_path):
        # Arrange
        blocks = self.BLOCKS
        # Act
        body = _save(blocks, tmp_path).element.body
        # Assert
        breaks = body.findall(".//" + qn("w:br"))
        assert [b.get(qn("w:type")) for b in breaks] == ["page"]

    def test_page_break_block_sits_between_neighbours(self, tmp_path):
        # Arrange
        blocks = self.BLOCKS
        # Act
        doc = _save(blocks, tmp_path)
        # Assert
        assert [p.text for p in doc.paragraphs] == ["Before", "", "After"]


class TestTableBlocks:
    def test_table_without_style_key_uses_table_grid(self, tmp_path):
        # Arrange
        block = {"type": "table", "rows": [["a", "b"], ["c", "d"]]}
        # Act
        table = _save([block], tmp_path).tables[0]
        # Assert
        assert table.style.name == "Table Grid"

    def test_table_without_header_key_leaves_first_row_unbolded(self, tmp_path):
        # Arrange
        block = {"type": "table", "rows": [["a", "b"], ["c", "d"]]}
        # Act
        table = _save([block], tmp_path).tables[0]
        # Assert
        runs = [r for c in table.rows[0].cells for r in c.paragraphs[0].runs]
        assert [r.bold for r in runs] == [None, None]

    @pytest.mark.parametrize("rows", [[["a"], ["b", "c", "d"]], [[], ["b", "c"]]])
    def test_no_cell_of_a_longer_row_is_left_out(self, tmp_path, rows):
        # Arrange
        blocks = [{"type": "table", "rows": rows}]
        # Act
        doc = _save(blocks, tmp_path)
        # Assert
        assert [c.text for c in doc.tables[0].rows[1].cells] == rows[1]

    def test_table_header_true_bolds_first_row(self, tmp_path):
        # Arrange
        block = {"type": "table", "header": True, "rows": [["H1", "H2"], ["a", "b"]]}
        # Act
        table = _save([block], tmp_path).tables[0]
        # Assert
        runs = [r for c in table.rows[0].cells for r in c.paragraphs[0].runs]
        assert [r.bold for r in runs] == [True, True]

    def test_table_header_true_leaves_body_rows_unbolded(self, tmp_path):
        # Arrange
        block = {"type": "table", "header": True, "rows": [["H1", "H2"], ["a", "b"]]}
        # Act
        table = _save([block], tmp_path).tables[0]
        # Assert
        runs = [r for c in table.rows[1].cells for r in c.paragraphs[0].runs]
        assert [r.bold for r in runs] == [None, None]

    def test_table_run_list_cell_concatenates_text(self, tmp_path):
        # Arrange
        cell_runs = [{"text": "plain "}, {"text": "bold", "bold": True}]
        block = {"type": "table", "rows": [[cell_runs, "str cell"]]}
        # Act
        cell = _save([block], tmp_path).tables[0].rows[0].cells[0]
        # Assert
        assert cell.text == "plain bold"

    def test_table_run_list_cell_keeps_run_formatting(self, tmp_path):
        # Arrange
        cell_runs = [{"text": "plain "}, {"text": "bold", "bold": True}]
        block = {"type": "table", "rows": [[cell_runs, "str cell"]]}
        # Act
        cell = _save([block], tmp_path).tables[0].rows[0].cells[0]
        # Assert
        assert [r.bold for r in cell.paragraphs[0].runs] == [None, True]

    def test_table_header_run_list_cell_is_bold_and_keeps_italic(self, tmp_path):
        # Arrange
        block = {
            "type": "table",
            "header": True,
            "rows": [[[{"text": "H", "italic": True}]], ["v"]],
        }
        # Act
        table = _save([block], tmp_path).tables[0]
        # Assert
        run = table.rows[0].cells[0].paragraphs[0].runs[0]
        assert (run.bold, run.italic) == (True, True)

    def test_table_style_override_applies_existing_style(
        self, styled_template, tmp_path
    ):
        # Arrange
        block = {"type": "table", "style": "Policy Table", "rows": [["a"]]}
        # Act
        table = _save([block], tmp_path, styled_template).tables[0]
        # Assert
        assert table.style.name == "Policy Table"

    def test_table_style_override_missing_style_raises_value_error(self, tmp_path):
        # Arrange
        block = {"type": "table", "style": "No Such Table", "rows": [["a"]]}
        # Act
        # Assert
        with pytest.raises(ValueError, match="No Such Table"):
            _save([block], tmp_path)
