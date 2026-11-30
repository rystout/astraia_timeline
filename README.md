# Astraia — Master Timeline

An interactive, offline-capable browser page for the chronology of the Royal
Commonwealth of Zeythari, generated from `Astraia_Master_Timeline.xlsx`.

Open `index.html` — that's the whole site, with the companion calendar
reference in `calendar.html`. No server, build step, framework, font download or
network access is involved.

## What's on the page

- **Timeline** — all 66 dated events, grouped under their era, with year range,
  duration, thread, certainty, peoples/places, notes and source. Search covers
  events, notes and sources; filters cover threads and certainty.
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

## Files

| File | Purpose |
| --- | --- |
| `index.html` | The generated timeline. |
| `calendar.html` | The generated calendar reference. |
| `build.py` | Reads the workbook and writes `index.html`. |
| `build_calendar.py` | Reads the calendar markdown and writes `calendar.html`. No packages required. |
| `Astraia_Master_Timeline.xlsx` | Source of truth for `index.html`: Timeline, Eras & Spans, Settings, Converter, Calendar, Open Questions, Naming Key, Change Log. |
| `The_Astraian_Calendar.md` | Source of truth for `calendar.html`. |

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

Both take optional input/output paths: `python3 build.py book.xlsx site.html`
and `python3 build_calendar.py notes.md reference.html`.

Do not hand-edit `index.html` or `calendar.html` — the generators overwrite them.
Dated content comes from the workbook and the calendar prose from the markdown;
the HTML/CSS/JS for both pages lives in `build.py` and `build_calendar.py`.

## Publishing on GitHub Pages

1. Push this repository to GitHub.
2. **Settings → Pages → Build and deployment**.
3. Source: **Deploy from a branch**; branch **main**, folder **/ (root)**; save.
4. The page is served at `https://<user>.github.io/<repo>/`.

No Actions workflow is needed: both pages are complete and self-contained, and
Jekyll passes them through untouched. Pages does not run the generators, so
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
