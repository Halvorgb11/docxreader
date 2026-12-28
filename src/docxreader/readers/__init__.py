"""Menyen over filtyper vi kan lese.

Hver leser er en funksjon `load(path) -> (blokker, metatekst)` som gjør en fil
om til `Block`-er. Verktøyene i tools.py kaller `load_document`, som velger
leser ut fra filendelsen.

Tabellformater (regneark, CSV) har i tillegg `load_tables(path) -> [Table]`,
som query_table bruker for å filtrere, sortere og summere rader.

Legge til en ny filtype (se også skillen .claude/skills/ny-filleser):
1. Lag readers/<format>.py med en `load(path)`-funksjon (og ev. `load_tables`).
2. Legg filendelsen inn i READERS (og ev. TABLE_READERS) under, med `_lazy`.
3. Trenger leseren en pakke, legg den til som en «extra» i pyproject.toml.
4. Nevn filtypen i docstringene i tools.py (en test sjekker at du ikke glemmer det).

Leserne importeres først når de brukes (`_lazy`). Da kan andre prosjekter bruke
docxreader med bare pakkene de trenger, f.eks. `docxreader[word]` for .docx,
uten LangChain og bibliotekene for e-post, regneark og PowerPoint.
"""

import importlib
import tempfile
from pathlib import Path

from docxreader.blocks import Block, DocumentError
from docxreader.readers.media_types import MIME_TYPES as MEDIA_TYPES
from docxreader.tables import Table


def _lazy(module: str, function: str, extra: str | None = None):
    """En leser som importerer `readers/<module>.py` først når den brukes.

    `extra` er navnet på extraen i pyproject.toml som har pakken leseren trenger
    (None for lesere som bare bruker standardbiblioteket). Mangler pakken, blir
    det en DocumentError som sier hva som må installeres, ikke en ImportError.
    """

    def load(path):
        try:
            reader = importlib.import_module(f"docxreader.readers.{module}")
        except ImportError as e:
            install = f" Installer docxreader[{extra}]." if extra else ""
            raise DocumentError(f"støtte for {Path(path).suffix} er ikke installert.{install}") from e
        return getattr(reader, function)(path)

    load.__qualname__ = f"{module}.{function}"  # pen visning i feilsøking
    return load


READERS = {
    ".docx": _lazy("word", "load", "word"),
    ".pptx": _lazy("powerpoint", "load", "pptx"),
    ".xlsx": _lazy("excel", "load", "xlsx"),
    ".csv": _lazy("csvfile", "load"),
    ".eml": _lazy("mail", "load_eml"),  # .eml klarer seg med standardbiblioteket
    ".msg": _lazy("mail", "load_msg", "outlook"),
    ".ics": _lazy("calendar", "load", "calendar"),
    ".md": _lazy("text", "load_markdown"),
    ".txt": _lazy("text", "load_plain"),
}

TABLE_READERS = {
    ".xlsx": _lazy("excel", "load_tables", "xlsx"),
    ".csv": _lazy("csvfile", "load_tables"),
}


def _pick_reader(path: str, readers: dict):
    """Finn filen og riktig leser. Kaster DocumentError med en forklaring
    hvis filen mangler eller filtypen ikke støttes."""
    file = Path(path)
    if not file.is_file():
        raise DocumentError(f"fant ingen fil på '{path}'.")
    reader = readers.get(file.suffix.lower())
    if reader is None:
        supported = ", ".join(readers)
        hint = " PDF og bilder kan du se med view_file." if file.suffix.lower() in MEDIA_TYPES else ""
        raise DocumentError(
            f"filtypen til '{path}' støttes ikke ({file.suffix or 'ingen filendelse'}). "
            f"Støttede filtyper: {supported}.{hint}"
        )
    return reader, file


def _run(reader, file: Path):
    """Kjør en leser med et sikkerhetsnett: et uventet unntak (en feil i et
    bibliotek eller i leseren) blir en DocumentError i stedet for å krasje
    agenten. Modellen får da en "Feil: …"-tekst den kan forholde seg til."""
    try:
        return reader(file)
    except DocumentError:
        raise
    except Exception as e:
        raise DocumentError(f"uventet feil ved lesing av '{file}' ({type(e).__name__}: {e}).") from e


def load_document(path: str) -> tuple[list[Block], str]:
    reader, file = _pick_reader(path, READERS)
    return _run(reader, file)


def _attachment_tables(path: str, attachment: str) -> list[Table]:
    """Tabellene i et regneark-/CSV-vedlegg i en e-post."""
    from docxreader.readers import mail  # her, så menyen kan importeres uten e-postbibliotekene

    file = Path(path)
    if not file.is_file():
        raise DocumentError(f"fant ingen fil på '{path}'.")
    if file.suffix.lower() not in (".eml", ".msg"):
        raise DocumentError("attachment kan bare brukes når path er en e-post (.eml eller .msg).")
    found = mail.find_attachment(_run(mail.load_mail, file), attachment, prefer=tuple(TABLE_READERS))
    reader = TABLE_READERS.get(Path(found.name).suffix.lower())
    if reader is None or found.data is None:
        raise DocumentError(
            f"vedlegget '{found.name}' er ikke et regneark eller en CSV-fil "
            f"(støttet: {', '.join(TABLE_READERS)}). Les det med read_section i stedet."
        )
    # Leserne tar en filsti, så vedlegget skrives til en midlertidig fil.
    with tempfile.TemporaryDirectory() as folder:
        temp_file = Path(folder) / found.name
        temp_file.write_bytes(found.data)
        try:
            return _run(reader, temp_file)
        except DocumentError as e:
            raise DocumentError(str(e).replace(str(temp_file), found.name)) from e


def load_media(path: str, attachment: str = "", pages: str = "") -> tuple[str, dict, str]:
    """En PDF eller et bilde – en fil, eller et vedlegg i en e-post – som
    (navn, LangChain-innholdsblokk, merknad). Brukes av view_file."""
    from docxreader.readers import mail, media  # her, så menyen kan importeres uten pypdf og Pillow

    file = Path(path)
    if not file.is_file():
        raise DocumentError(f"fant ingen fil på '{path}'.")
    if attachment:
        if file.suffix.lower() not in (".eml", ".msg"):
            raise DocumentError("attachment kan bare brukes når path er en e-post (.eml eller .msg).")
        found = mail.find_attachment(_run(mail.load_mail, file), attachment, prefer=tuple(MEDIA_TYPES))
        if found.data is None:
            raise DocumentError(f"vedlegget '{found.name}' er ikke en fil (les det med read_section).")
        name, data = found.name, found.data
    else:
        name, data = file.name, file.read_bytes()
    block, note = media.media_block(name, data, pages)
    return name, block, note


def load_table(path: str, sheet: str = "", attachment: str = "") -> Table:
    """Én tabell fra et regneark eller en CSV-fil – eller fra et slikt vedlegg
    i en e-post (`attachment`).

    `sheet` velger ark (uten hensyn til store/små bokstaver, og "Ark: " foran
    er lov, siden modellen ofte kopierer overskriften fra innholdsfortegnelsen).
    Tomt `sheet` går bare når filen har ett ark med innhold.
    """
    if attachment:
        tables = [t for t in _attachment_tables(path, attachment) if t.header]
    else:
        reader, file = _pick_reader(path, TABLE_READERS)
        tables = [t for t in _run(reader, file) if t.header]
    if not tables:
        raise DocumentError(f"'{path}' inneholder ingen tabelldata.")

    names = ", ".join(t.name for t in tables)
    wanted = sheet.strip().removeprefix("Ark:").removeprefix("ark:").strip().casefold()
    wanted = wanted.removesuffix("(skjult)").strip()
    if len(tables) == 1:
        return tables[0]  # bare én tabell (f.eks. CSV): arknavnet spiller ingen rolle
    if not wanted:
        raise DocumentError(f"filen har flere ark; oppgi sheet. Ark: {names}.")
    for exact in (True, False):
        hits = [t for t in tables if (t.name.casefold() == wanted if exact else wanted in t.name.casefold())]
        if len(hits) == 1:
            return hits[0]
    if len(hits) > 1:
        options = ", ".join(t.name for t in hits)
        raise DocumentError(f"'{sheet}' passer flere tabeller: {options}. Oppgi tabellnavnet, f.eks. '{hits[0].name}'.")
    raise DocumentError(f"fant ikke ett entydig ark '{sheet}'. Ark med innhold: {names}.")
