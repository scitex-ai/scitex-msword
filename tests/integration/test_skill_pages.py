"""The Python examples of the skill pages can be run as they stand."""

import os
import re
from pathlib import Path

import pytest
from docx import Document

import scitex_msword

SKILLS = Path(scitex_msword.__file__).parent / "_skills" / "scitex-msword"
PAGES = ["02_quick-start.md", "03_python-api.md"]
EXAMPLES = [
    pytest.param(code, id=f"{name}-{number}")
    for name in PAGES
    for number, code in enumerate(
        re.findall(r"```python\n(.*?)```", (SKILLS / name).read_text("utf-8"), re.S)
    )
]


@pytest.fixture
def folder(tmp_path):
    """The working folder of a reader, with the two files of the examples."""
    for name, sentence in [("draft", "We slept."), ("revised", "We slept well.")]:
        document = Document()
        document.add_heading("Introduction", 1)
        document.add_paragraph(sentence)
        document.save(str(tmp_path / f"{name}.docx"))
    before = os.getcwd()
    os.chdir(tmp_path)
    yield tmp_path
    os.chdir(before)


@pytest.mark.parametrize("code", EXAMPLES)
def test_example_of_a_skill_page_runs(code, folder):
    # Arrange
    names = {"__name__": "example"}
    # Act
    exec(compile(code, "example", "exec"), names)
    # Assert
    assert names["sxm"] is scitex_msword


def test_api_page_names_every_public_function():
    # Arrange
    page = (SKILLS / "03_python-api.md").read_text("utf-8")
    # Act
    missing = [n for n in scitex_msword.__all__ if n not in page and n != "__version__"]
    # Assert
    assert missing == []


if __name__ == "__main__":
    pytest.main([os.path.abspath(__file__)])
