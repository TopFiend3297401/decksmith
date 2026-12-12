# decksmith

**A Claude Code plugin that turns a JSON deck spec into a real PowerPoint file, with nothing to install but Python.**

Describe a deck as JSON (title, bullets, stats, columns, quote, closing) and `build_deck.py` writes a
genuine `.pptx`. It emits Office Open XML directly with the Python standard library, so there are no
packages to install and it runs anywhere Python 3.8+ does. The output opens in PowerPoint, LibreOffice
Impress, Keynote and Google Slides. The bundled `pptx-deck` skill lets Claude write the spec and run the
generator whenever you ask for slides.

![The seven slide types, rendered from the example deck](docs/img/example-deck.png)

*All seven slide types from `skills/pptx-deck/examples/example-deck.json`, built with `build_deck.py` and
rendered to PDF with LibreOffice (default theme).*

## What it does

| | |
|---|---|
| **Slide types** | `title`, `section`, `bullets`, `stats`, `columns`, `quote`, `closing`, 16:9 |
| **Theme** | Brand, accent, background, surface, text and muted colours plus a font, all optional hex values in the spec |
| **Furniture** | Optional footer text and page numbers on content slides |
| **Output folder** | If `DECKSMITH_OUTPUT_DIR` is set, a bare output filename is written there (an explicit path wins) |
| **Not yet** | Text and shapes only (v0.1): no images, charts or speaker notes |

The full spec schema and the content rules that keep decks good live in
[`skills/pptx-deck/SKILL.md`](skills/pptx-deck/SKILL.md).

## How it fits

```mermaid
flowchart LR
  user["You ask Claude<br/>for slides"] --> skill["skills/pptx-deck/SKILL.md<br/>schema + content rules"]
  skill -- "writes" --> spec[("spec.json")]
  spec --> gen["scripts/build_deck.py<br/>Deck builds slide XML"]
  gen -- "zipfile, stdlib only" --> pptx[("deck.pptx")]
  env["DECKSMITH_OUTPUT_DIR<br/>(optional)"] -.-> gen
  pptx --> apps["PowerPoint, Impress,<br/>Keynote, Google Slides"]
```

| Path | Role |
|---|---|
| `.claude-plugin/plugin.json`, `marketplace.json` | plugin metadata and a one-plugin marketplace |
| `skills/pptx-deck/SKILL.md` | what Claude reads: workflow, spec schema, slide types |
| `skills/pptx-deck/scripts/build_deck.py` | the generator (one file, standard library only) |
| `skills/pptx-deck/examples/example-deck.json` | a spec that uses every slide type |

## Quick start

Prerequisite: Python 3.8+. For the Claude Code plugin, Claude Code too.

```bash
# As a Claude Code plugin (use the clone path or the repository's git URL)
/plugin marketplace add /path/to/decksmith
/plugin install decksmith
```

```bash
# Or directly, with no Claude involved
git clone <repository-url> decksmith && cd decksmith
python3 skills/pptx-deck/scripts/build_deck.py skills/pptx-deck/examples/example-deck.json out.pptx
```

To check the file opens in a real renderer (optional, needs LibreOffice):

```bash
soffice --headless --convert-to pdf out.pptx
```

There is no test suite; the example deck above is the smoke test.

## Licence

**There is no `LICENSE` file in this repository yet**, so no licence is granted: all rights are
reserved by default. There are no third-party dependencies and no vendored code.
