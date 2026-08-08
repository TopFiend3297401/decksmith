---
name: pptx-deck
description: Generate a real PowerPoint (.pptx) file from a JSON deck spec — title, section, bullets, stats, columns, quote and closing slides with a configurable brand theme. Use whenever the user asks for a presentation, pitch deck, slides, or a .pptx deliverable. Zero dependencies (Python 3.8+ stdlib only).
---

# pptx-deck — build .pptx decks from a JSON spec

Author a deck spec as JSON, then run the bundled generator:

```bash
python3 "${CLAUDE_PLUGIN_ROOT}/skills/pptx-deck/scripts/build_deck.py" spec.json out.pptx
```

The output is genuine Office Open XML — it opens in PowerPoint, LibreOffice
Impress, Keynote and Google Slides. No pip packages needed, ever.

## Workflow

1. **Plan the story first** — a deck is an argument, not a document. One idea
   per slide; a 12–15 slide pitch beats a 30-slide dump. Lead with the
   audience's problem, not the product.
2. **Write the spec** (schema below) to a working file.
3. **Generate**, then **validate**: if `soffice` exists, smoke-test with
   `soffice --headless --convert-to pdf out.pptx` — a successful conversion
   proves the file parses in a real renderer. Otherwise `unzip -t` at minimum.
4. Iterate on wording; regenerate is instant.

## Spec schema

```jsonc
{
  "meta":   { "title": "…", "author": "…" },        // document properties
  "footer": "Shown bottom-left of content slides",  // optional
  "theme": {                                        // all optional, hex without #
    "brand": "1E3A8A",     // dark brand colour (title/section/closing bg)
    "accent": "F59E0B",    // ticks, bullets, stat bars
    "bg": "FFFFFF",        // content slide background
    "surface": "F1F5F9",   // card/tile fill
    "text": "0F172A", "muted": "64748B",
    "onBrand": "FFFFFF", "onBrandMuted": "BFDBFE",
    "font": "Calibri"
  },
  "slides": [ /* see slide types */ ]
}
```

### Slide types

| type | fields |
|---|---|
| `title` | `title`, `subtitle`, `presenter`, `date`, `contact` |
| `section` | `title`, `subtitle`, `number` (big accent numeral) |
| `bullets` | `title`, `kicker` (small uppercase eyebrow), `bullets`, `columns` (1 or 2), `aside` (italic callout strip at the bottom) |
| `stats` | `title`, `kicker`, `items: [{value, label}]` (max 4), `note` |
| `columns` | `title`, `kicker`, `items: [{h, body}]` (max 3 cards; `body` may be a string or list of paragraphs) |
| `quote` | `text`, `attribution` |
| `closing` | `title`, `lines: []` (CTA/contact lines) |

A `bullets` entry is either a plain string or
`{"lead": "Bold opener", "t": "rest of the line", "sub": ["dash sub-point", …]}`.

## Content rules that keep decks good

- ≤ 5 top-level bullets per slide; if you need more, split the slide or use
  `columns: 2`.
- `stats` values are short ("63", "£0", "24/7") — the label carries meaning.
- Kickers name the section of the argument ("THE PROBLEM", "USE CASE").
- Never fabricate numbers, logos, or testimonials for the user's deck — ask
  or leave them out.
- Keep claims honest: a pitch that overstates gets the user embarrassed in
  the room.

## Output location

If the environment sets `DECKSMITH_OUTPUT_DIR`, a bare output filename lands
there (an explicit path always wins). Users typically point it at a synced
folder (Nextcloud/Syncthing) so decks appear on all their machines — prefer a
bare filename unless the user names a destination.

## Limitations (v0.1)

Text and shapes only — no images, charts, or speaker notes yet. Wide tables
belong in a doc, not a slide.
