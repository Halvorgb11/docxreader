"""Tester for menyen (readers.READERS) og det som gjelder alle filtyper."""

import pytest

from docxreader.readers import READERS, TABLE_READERS
from docxreader.tools import ALL_TOOLS, query_table, read_document, view_file

# Verktøyene som leser alle filtypene i READERS (query_table og view_file har egne lister).
DOCUMENT_TOOLS = [t for t in ALL_TOOLS if t not in (query_table, view_file)]


def test_tools_have_names_and_argument_descriptions():
    assert [t.name for t in ALL_TOOLS] == [
        "read_document", "document_outline", "read_section", "search_document", "query_table", "view_file",
    ]
    # parse_docstring=True legger Args-beskrivelsen inn i skjemaet modellen ser.
    for t in ALL_TOOLS:
        assert "description" in t.args["path"]


@pytest.mark.parametrize("suffix", READERS)
def test_every_supported_file_type_is_mentioned_in_every_tool(suffix):
    # Modellen vet bare det som står i beskrivelsene. Legger du til en filtype
    # i READERS uten å nevne den i docstringene, feiler denne testen.
    for t in DOCUMENT_TOOLS:
        assert suffix in t.description, f"{t.name} nevner ikke {suffix}"


@pytest.mark.parametrize("suffix", TABLE_READERS)
def test_every_table_file_type_is_mentioned_in_query_table(suffix):
    assert suffix in query_table.description
    assert suffix in READERS  # tabellfiler skal også kunne leses som dokumenter


def test_unsupported_file_type_lists_supported_types(tmp_path):
    f = tmp_path / "data.xyz"
    f.write_text("hei")
    result = read_document.invoke({"path": str(f)})
    assert result.startswith("Feil:")
    assert "støttes ikke" in result
    assert ".docx" in result and ".pptx" in result


def test_suffix_is_case_insensitive(tmp_path):
    f = tmp_path / "NOTAT.MD"
    f.write_text("# Hei\n\nTekst.")
    assert "# Hei" in read_document.invoke({"path": str(f)})


# --- Felles logikk i blocks.py ------------------------------------------------

from docxreader.blocks import split_sentences  # noqa: E402


@pytest.mark.parametrize("text, expected", [
    ("Første. Andre!", ["Første.", "Andre!"]),
    ("Møtet er kl. 10 i rom Fjorden. Ta med PC.", ["Møtet er kl. 10 i rom Fjorden.", "Ta med PC."]),
    ("Fristen er 8. oktober. Ikke glem.", ["Fristen er 8. oktober.", "Ikke glem."]),
    ("Gjelder fra 1. januar 2027. De erstatter reglene.", ["Gjelder fra 1. januar 2027.", "De erstatter reglene."]),
    ("Vi har f.eks. Oslo og Bergen. Ferdig.", ["Vi har f.eks. Oslo og Bergen.", "Ferdig."]),
])
def test_split_sentences_handles_norwegian_abbreviations_and_dates(text, expected):
    assert split_sentences(text) == expected


def test_top_level_heading_wins_when_same_name_is_nested(tmp_path):
    f = tmp_path / "a.md"
    f.write_text("## Innledning\nØverst.\n## Kapittel\n### Innledning\nNede.")
    from docxreader.tools import read_section

    assert read_section.invoke({"path": str(f), "heading": "Innledning"}) == "## Innledning\n\nØverst."


def test_unexpected_reader_crash_becomes_error_text(tmp_path, monkeypatch):
    # Et verktøy skal aldri krasje agenten – heller ikke ved feil i et bibliotek.
    from docxreader import readers

    def crash(path):
        raise UnicodeDecodeError("utf-8", b"\xff", 0, 1, "invalid start byte")

    monkeypatch.setitem(readers.READERS, ".md", crash)
    f = tmp_path / "a.md"
    f.write_text("hei")
    result = read_document.invoke({"path": str(f)})
    assert result.startswith("Feil: uventet feil ved lesing av")
    assert "UnicodeDecodeError" in result


# --- Lesere som importeres først når de brukes (docxreader 0.2.0) ---


def test_missing_package_gives_install_hint(tmp_path, monkeypatch):
    # Uten python-docx (extraen `word`) skal .docx gi en forklaring, ikke en ImportError.
    import importlib

    from docxreader.blocks import DocumentError
    from docxreader.readers import load_document

    real_import = importlib.import_module

    def without_word(name, *args):
        if name == "docxreader.readers.word":
            raise ImportError("No module named 'docx'")
        return real_import(name, *args)

    monkeypatch.setattr(importlib, "import_module", without_word)
    f = tmp_path / "a.docx"
    f.write_bytes(b"")
    with pytest.raises(DocumentError, match=r"støtte for \.docx er ikke installert\. Installer docxreader\[word\]"):
        load_document(str(f))


def test_reader_menu_does_not_import_heavy_libraries():
    # Andre prosjekter (f.eks. flashkort) bruker menyen med bare `docxreader[word]`.
    # Egen prosess, så moduler andre tester har importert ikke teller med.
    import subprocess
    import sys

    code = (
        "import sys, docxreader.readers, docxreader.blocks; "
        "heavy = ['langchain_core', 'langchain', 'extract_msg', 'pptx', 'openpyxl', 'docx', 'PIL', 'pypdf']; "
        "print([m for m in heavy if m in sys.modules])"
    )
    result = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, check=True)
    assert result.stdout.strip() == "[]"
