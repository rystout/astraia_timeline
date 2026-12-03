# Astraia — Master Timeline

An interactive, offline-capable browser page for the chronology of the Royal
Commonwealth of Zeythari, generated from `Astraia_Master_Timeline.xlsx`.

Open `index.html` — that's the whole site, with the companion calendar
reference in `calendar.html` and the pantheon index in `pantheon.html`. No
server, build step, framework, font download or network access is involved.

## What's on the page

- **Timeline** — all 66 dated events, grouped under their era, with year range,
  duration, thread, certainty, peoples/places,   notes and source. Search covers
  events, notes and sources; filters cover threads and certainty. A word in
  quotes is matched whole — `"Kairon"` finds Kairon but not Anno Kaironis,
  which a bare `Kairon` does — and several terms must all match. A link can
  also narrow to one thread: `index.html?thread=Divine#timeline` shows only the
  Divine events.
- **One switch for the reckoning** — every date can be read as A.S. (negative
  years as P.A.), A.K. (negatives as B.K.), years before present, or lifetimes ago.
- **Eras & spans** — the workbook's spans on a proportional A.S. axis; overlapping
  spans get their own line. Click a span to pull up the events inside it.
- **Converter** — year + reckoning in, A.S./A.K./years before present/lifetimes
  and the eras at that date out. The calibration panel (present year, A.S. of
  1 A.K., lifespan) recalculates those figures everywhere and is remembered in
  `localStorage`.
- **Open questions** — the 20 unresolved items with why each matters.
- **Naming key** — terms that are easy to confuse (for example the Tempest Dominion versus the Tyranny of Azharek), from the workbook's “Naming Key” tab.
- **Calendar reference** — a separate page (`calendar.html`) holding the full
  calendar document: the reckonings and their conversion, the named eras, the
  337-day year, the week, the twelve months, Nyxvigil, the moons, the six
  resonance seasons, the astronomical foundations, a condensed visual timeline
  and the key fixed dates table.
- **Export** — the currently filtered events as CSV (spreadsheet-ready, UTF-8)
  or JSON (all fields plus the active filters and calibration).

## The pantheon page

`pantheon.html` is a searchable index of the world's gods: one entry per deity
with their domains, holy symbol, house and office, a portrait, a short summary
in brief, and then the full account — their theology, how to read their holy
symbol, and how they are worshiped. Search covers names, domains, symbols,
summaries and the full accounts; the generation chips and the domain list
narrow it further, and each entry has its own link
(`pantheon.html#kairon`). Names inside an entry's parents, consort and mentor
fields are links, and the relations the record writes only once — children,
siblings, those a deity mentors — are listed for both sides, so every god's
kin are reachable from their own entry. Each entry counts the dated events
that name its deity, links to that whole-word search on the timeline, and
lists those events by year, thread and name, each filtering the timeline to
that event's thread (`index.html?thread=Divine#timeline`). It is generated
from `Astraia_Pantheon.md`, which condenses the codex — the codex itself
remains the primary account.

## Files

| File | Purpose |
| --- | --- |
| `index.html` | The generated timeline. |
| `calendar.html` | The generated calendar reference. |
| `pantheon.html` | The generated pantheon index. |
| `favicon.svg` | The tab icon, shared by all three pages. |
| `build.py` | Reads the workbook and writes `index.html`. |
| `build_calendar.py` | Reads the calendar markdown and writes `calendar.html`. No packages required. |
| `build_pantheon.py` | Reads the pantheon markdown and writes `pantheon.html`. No packages required. |
| `Astraia_Master_Timeline.xlsx` | Source of truth for `index.html`: Timeline, Eras & Spans, Settings, Converter, Calendar, Open Questions, Naming Key, Change Log. |
| `The_Astraian_Calendar.md` | Source of truth for `calendar.html`. |
| `Astraia_Pantheon.md` | Source of truth for `pantheon.html`: one section per deity — its fields, its summary, and a `### Heading` account for its theology, description, symbol and worship. |
| `pantheon_roster.csv` | The codex's roster tables flattened to one row per deity — the base `Astraia_Pantheon.md` was seeded from. |
| `portraits/` | Deity portraits used by `pantheon.html`, one file per deity slug. |
| `work/` | One-off tooling, not needed to build the pages: `roster.py` (codex → roster CSV and markdown skeleton), `thumbnails.py` (full-size portraits → the stubs in `portraits/`) and the .docx diff scripts. |

## Editing

Edit the spreadsheet, then regenerate the page:

```sh
python3 -m venv .venv
.venv/bin/pip install openpyxl
.venv/bin/python build.py
```

Edit the calendar markdown, then regenerate the reference page:

```sh
python3 build_calendar.py
```

Edit the pantheon markdown, then regenerate the index page:

```sh
python3 build_pantheon.py
```

All three take optional input/output paths: `python3 build.py book.xlsx site.html`,
`python3 build_calendar.py notes.md reference.html` and
`python3 build_pantheon.py Astraia_Pantheon.md pantheon.html`.

The pantheon skeleton is rebuilt from the codex's roster tables, which needs no
packages either. Summaries written in `Astraia_Pantheon.md` are kept, so a roster
change can be pulled in without losing prose:

```sh
python3 work/roster.py "../Pantheon of the Loom (19thEd).docx" \
  pantheon_roster.csv --md Astraia_Pantheon.md
```

New or replaced portraits are downscaled into `portraits/` the same way (this
one needs Pillow, and only has to be run when the art changes):

```sh
python3 work/thumbnails.py "../Pantheon Portraits" portraits
```

Do not hand-edit `index.html`, `calendar.html` or `pantheon.html` — the
generators overwrite them.
Dated content comes from the workbook and the calendar prose from the markdown;
the HTML/CSS/JS for both pages lives in `build.py` and `build_calendar.py`.

## Publishing on GitHub Pages

1. Push this repository to GitHub.
2. **Settings → Pages → Build and deployment**.
3. Source: **Deploy from a branch**; branch **main**, folder **/ (root)**; save.
4. The page is served at `https://<user>.github.io/<repo>/`.

No Actions workflow is needed: all three pages are complete and self-contained,
and Jekyll passes them through untouched. Pages does not run the generators, so
commit the regenerated HTML alongside your source edits.

## Local screenshots (optional)

`.screenshots/` holds reference captures and sample exports and is git-ignored.
To take new ones, install Playwright's Chromium once, then use its CLI:

```sh
npx playwright install chromium
npx playwright screenshot --browser=chromium --viewport-size="390,844" \
  --full-page --wait-for-timeout=800 "file://$PWD/index.html" shot.png
```

Append `#eras`, `#converter`, `#questions` or `#names` to the URL to capture another tab.
