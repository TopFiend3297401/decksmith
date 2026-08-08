# decksmith

A Claude Code plugin that generates real PowerPoint (`.pptx`) presentations
from a JSON deck spec. Zero dependencies — the generator emits Office Open XML
directly with the Python standard library, so it runs on any machine with
Python 3.8+. Output opens in PowerPoint, LibreOffice Impress, Keynote and
Google Slides.

## Install (as a Claude Code plugin)

```
/plugin marketplace add /path/to/decksmith    # or the git URL
/plugin install decksmith
```

The `pptx-deck` skill then triggers whenever you ask for a deck/slides/pptx.

## Use directly (no Claude required)

```bash
python3 skills/pptx-deck/scripts/build_deck.py skills/pptx-deck/examples/example-deck.json out.pptx
```

## What it does

Seven slide types (title, section, bullets, stats, columns, quote, closing),
a brandable theme (colours + font), footer + page numbers, 16:9. See
`skills/pptx-deck/SKILL.md` for the full spec schema and the content rules
that keep decks good.

## Limitations

v0.1 is text and shapes only — no images, charts, or speaker notes.
