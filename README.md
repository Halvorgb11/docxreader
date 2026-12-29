# docxreader

[![CI](https://github.com/Halvorgb11/docxreader/actions/workflows/ci.yml/badge.svg)](https://github.com/Halvorgb11/docxreader/actions/workflows/ci.yml)
[![Lisens: MIT](https://img.shields.io/badge/lisens-MIT-blue.svg)](LICENSE)

LangChain-verktøy (`@tool`) som lar en Claude-agent lese dokumenter: Word (.docx), PowerPoint (.pptx), Excel (.xlsx), CSV (.csv), e-post (.eml, .msg – med vedlegg), kalender (.ics), Markdown (.md) og tekst (.txt).

Målet er et lager av fillesere: hver filtype er én modul i `src/docxreader/readers/`, og alle deler de samme fire verktøyene (`read_document`, `document_outline`, `read_section`, `search_document`). Regneark og CSV har i tillegg `query_table` for å filtrere, sortere, telle, summere og regne ut rader (også i e-postvedlegg), og `view_file` sender PDF-er og bilder rett til Claude.

## Oppsett

```bash
uv sync                 # installer avhengigheter i .venv
cp .env.example .env    # legg inn ANTHROPIC_API_KEY
uv run docxreader "Hva står det i samples/prosjektplan.docx?"   # ett spørsmål
uv run docxreader                                                # chat med minne (/ny, /avslutt)
uv run pytest           # tester (uten Claude)
uv run ruff check .     # lint
```

### Bare leserne, i et annet prosjekt

Avhengighetene er «extras», så et annet prosjekt kan hente bare leserne det trenger, uten LangChain:

```bash
uv add --editable ../docxreader --extra word          # bare .docx (python-docx)
uv add --editable ../docxreader --extra word --extra pptx --extra xlsx
```

```python
from docxreader.readers import load_document
blocks, meta = load_document("rapport.docx")   # Block: markdown, heading_level, is_table, rows
```

Extras: `word`, `pptx`, `xlsx`, `outlook` (.msg), `calendar` (.ics), `media` (PDF/bilder til `view_file`), `agent` (LangChain) og `all`. .md, .txt, .csv og .eml trenger ingen.

## Lisens

[MIT](LICENSE). Outlook-filene i `samples/outlook/` er hentet fra MSGReader og mapi og har egne MIT-lisenser (se `samples/outlook/README.md`).
