#!/usr/bin/env python3
"""Build calendar.html from The_Astraian_Calendar.md.

    python3 build_calendar.py The_Astraian_Calendar.md calendar.html

The page is self-contained and shares the visual language of index.html: no
external scripts, fonts or network calls. Only the markdown subset used by the
calendar document is supported (headings, tables, lists, fenced blocks,
blockquotes, bold/italic, horizontal rules), so no packages are required.
"""
import html
import re
import sys
import unicodedata

CSS = r"""
:root {
  --bg:#f3efe6; --card:#fffdf8; --ink:#1a1815; --muted:#6c6456; --faint:#8d8474;
  --line:#e4ddce; --line-soft:#efe9dc; --gold:#9a7a2f; --gold-soft:#c9a44a;
  --deep:#0b1020; --deep-2:#141a2c;
  --serif:"Iowan Old Style","Palatino Linotype",Palatino,Georgia,"Times New Roman",serif;
  --sans:-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Helvetica,Arial,sans-serif;
  --mono:ui-monospace,SFMono-Regular,"SF Mono",Menlo,Consolas,"Liberation Mono",monospace;
  --shadow:0 1px 2px rgba(26,24,21,.05),0 10px 30px -18px rgba(26,24,21,.25);
}
* { box-sizing:border-box; }
html { scroll-behavior:smooth; }
body { margin:0; background:var(--bg); color:var(--ink); font:16px/1.62 var(--sans);
  -webkit-font-smoothing:antialiased; }
a { color:inherit; }
:focus-visible { outline:2px solid var(--gold); outline-offset:2px; }

/* ---------- hero (shared with index.html) ---------- */
.hero { position:relative; overflow:hidden; background:
    radial-gradient(900px 420px at 82% -18%, rgba(201,164,74,.30), transparent 62%),
    radial-gradient(620px 320px at 4% 120%, rgba(96,120,196,.24), transparent 65%),
    linear-gradient(160deg,#0b1020 0%,#111829 58%,#0a0f1c 100%);
  color:#efe9da; }
.hero::before { content:""; position:absolute; inset:0; pointer-events:none; opacity:.55;
  background-image:
    radial-gradient(1.4px 1.4px at 12% 22%, #fff 50%, transparent 51%),
    radial-gradient(1.1px 1.1px at 28% 68%, #fff 50%, transparent 51%),
    radial-gradient(1.6px 1.6px at 44% 12%, #fff 50%, transparent 51%),
    radial-gradient(1px 1px at 58% 44%, #fff 50%, transparent 51%),
    radial-gradient(1.5px 1.5px at 71% 26%, #fff 50%, transparent 51%),
    radial-gradient(1.1px 1.1px at 84% 62%, #fff 50%, transparent 51%),
    radial-gradient(1.3px 1.3px at 92% 18%, #fff 50%, transparent 51%),
    radial-gradient(1px 1px at 38% 84%, #fff 50%, transparent 51%),
    radial-gradient(1.2px 1.2px at 66% 88%, #fff 50%, transparent 51%),
    radial-gradient(1px 1px at 6% 52%, #fff 50%, transparent 51%);
  background-size:520px 380px; }
.wrap { max-width:1120px; margin:0 auto; padding:0 26px; }
.hero .wrap { position:relative; padding-top:46px; padding-bottom:34px; }
.kicker { margin:0; font-size:11.5px; letter-spacing:.24em; text-transform:uppercase;
  color:var(--gold-soft); }
.kicker-sub { margin:8px 0 0; font:400 clamp(16px,2.2vw,19px)/1.45 var(--serif);
  font-style:italic; color:#e6d9b8; max-width:72ch; }
.kicker-byline { margin:12px 0 0; font-size:11px; line-height:1.7;
  letter-spacing:.1em; text-transform:uppercase; color:#9aa3b8; }
.kicker-byline span { color:#c9d1e2; }
.hero h1 { margin:0; font:400 clamp(38px,6vw,58px)/1.02 var(--serif); letter-spacing:.01em; }
.hero h1 em { font-style:italic; color:#f0dfb6; }
.lede { margin:14px 0 0; max-width:64ch; color:#c5c8d4; font-size:15.5px; }
.hero-links { display:flex; flex-wrap:wrap; gap:12px 22px; margin-top:24px;
  padding-top:18px; border-top:1px solid rgba(255,255,255,.12); font-size:13.5px; }
.hero-links a { color:#e9dcbd; text-decoration:none; border-bottom:1px solid rgba(233,220,189,.35);
  padding-bottom:1px; }
.hero-links a:hover { color:#fff; border-bottom-color:#fff; }

/* ---------- contents ---------- */
main { padding:30px 0 70px; }
.toc { background:var(--card); border:1px solid var(--line); border-radius:13px;
  box-shadow:var(--shadow); padding:16px 20px 18px; margin-bottom:22px; }
.toc h2 { margin:0 0 10px; font:400 15px/1.3 var(--serif); letter-spacing:.01em;
  color:var(--muted); text-transform:uppercase; letter-spacing:.14em; font-size:10.5px; }
.toc ol { margin:0; padding:0; list-style:none; columns:2; column-gap:34px; }
.toc li { break-inside:avoid; margin:0 0 3px; font-size:13.5px; }
.toc a { text-decoration:none; color:#4b4539; }
.toc a:hover { color:var(--ink); text-decoration:underline; text-underline-offset:2px; }
.toc .n { color:var(--gold); font-variant-numeric:tabular-nums; margin-right:7px; }

/* ---------- document ---------- */
.doc { background:var(--card); border:1px solid var(--line); border-radius:13px;
  box-shadow:var(--shadow); padding:34px clamp(18px,4vw,52px) 44px; max-width:none; }
.doc > *:first-child { margin-top:0; }
.doc h2 { font:400 clamp(22px,3vw,27px)/1.22 var(--serif); letter-spacing:.01em;
  margin:46px 0 4px; padding-bottom:8px; border-bottom:2px solid #241f18; }
.doc h3 { font:400 19px/1.3 var(--serif); margin:30px 0 2px; color:#241f18; }
.doc h4 { font:600 13px/1.35 var(--sans); letter-spacing:.1em; text-transform:uppercase;
  color:var(--muted); margin:24px 0 2px; }
.doc p { margin:12px 0 0; font-size:15.5px; }
.doc ul { margin:10px 0 0; padding-left:22px; }
.doc li { margin:5px 0; font-size:15.5px; }
.doc strong { font-weight:600; }
.doc em { font-style:italic; }
.doc hr.rule { border:0; border-top:1px solid var(--line); margin:34px 0; }
.doc blockquote { margin:20px 0 0; padding:13px 18px; background:#fbf6e6;
  border:1px solid #e7d9ac; border-left:3px solid var(--gold-soft); border-radius:0 9px 9px 0; }
.doc blockquote p { margin:0; font-size:14.5px; color:#4b4539; }
.tablewrap { margin:16px 0 0; overflow-x:auto; }
table.doc { width:100%; border-collapse:collapse; font-size:13.5px; }
table.doc th { text-align:left; font-size:10.5px; letter-spacing:.09em; text-transform:uppercase;
  color:var(--faint); font-weight:600; padding:8px 11px; border-bottom:1px solid var(--line);
  white-space:nowrap; }
table.doc td { padding:9px 11px; border-bottom:1px solid var(--line-soft); vertical-align:top; }
table.doc tr:last-child td { border-bottom:0; }
table.doc tbody tr:nth-child(even) { background:rgba(243,239,230,.45); }
pre.ascii { margin:18px 0 0; padding:18px 20px; background:var(--deep); color:#ded8c6;
  border-radius:11px; overflow-x:auto; font:12.5px/1.55 var(--mono); tab-size:4; }
pre.ascii code { font:inherit; white-space:pre; }
.doc p:first-child, .doc table.doc { margin-top:10px; }

/* ---------- footer ---------- */
footer { border-top:1px solid var(--line); padding:22px 0 54px; color:var(--faint);
  font-size:12.5px; }
footer a { color:var(--muted); }

@media (max-width:760px) {
  .wrap { padding:0 17px; }
  .hero .wrap { padding-top:34px; padding-bottom:26px; }
  .toc ol { columns:1; }
  .doc { padding:24px 16px 32px; }
  .doc h2 { margin-top:34px; }
  table.doc { font-size:12.5px; }
  table.doc th, table.doc td { padding:7px 9px; }
  pre.ascii { font-size:11px; padding:14px; }
}
@media print {
  body { background:#fff; }
  .hero { color:#000; background:#fff; border-bottom:2px solid #000; }
  .hero h1, .hero h1 em { color:#000; }
  .lede, .kicker, .kicker-sub, .kicker-byline, .kicker-byline span, .hero-links { color:#333; }
  .toc, .doc { box-shadow:none; border:0; padding:0; }
  .doc h2 { break-after:avoid; }
  .tablewrap { overflow:visible; }
  pre.ascii { background:#fff; color:#000; border:1px solid #999; }
}
"""

SHELL = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Astraia — The Calendar</title>
<link rel="icon" href="favicon.svg" type="image/svg+xml">
<style>__CSS__</style>
</head>
<body>

<header class="hero">
  <div class="wrap">
    <p class="kicker">Official Timeline of Recorded History</p>
    <p class="kicker-sub">A Standard Chronicle of Recorded Events, Treaties, Successions, and Civilizational Developments of Astraia</p>
    <p class="kicker-byline">Prepared by the College of History and Governance<br><span>Universalis Collegium &middot; Harborlight University &middot; Marinthal City, Reefhaven Commonwealth</span></p>
    <h1 style="margin-top:18px">Astraia <em>— The Calendar</em></h1>
    <p class="lede">The civil, historical and astronomical calendar of Astraia: a 337-day
      year, twelve 28-day months, the day outside time, the six resonance seasons, and every
      reckoning scholars use to number the years.</p>
    <div class="hero-links">
      <a href="index.html">&larr; Master Timeline</a>
      <a href="index.html#converter">Convert a year</a>
      <a href="pantheon.html">The Pantheon</a>
    </div>
  </div>
</header>

<main>
  <div class="wrap">
    <nav class="toc" aria-label="Contents">
      <h2>Contents</h2>
      __TOC__
    </nav>
    <article class="doc">
__BODY__
    </article>
  </div>
</main>

<footer>
  <div class="wrap">
    Calendar reference generated from <code>The_Astraian_Calendar.md</code> &middot;
    __SECTIONS__ sections, __TABLES__ tables &middot; no external scripts, fonts or network calls.
    Dated events are browsable on the <a href="index.html">master timeline</a>.
  </div>
</footer>

</body>
</html>
"""


def esc(text):
    return html.escape(text, quote=False)


def inline(text):
    """Bold, italic, and inline code for the small subset the document uses."""
    out = esc(text)
    out = re.sub(r"`([^`]+)`", r"<code>\1</code>", out)
    out = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", out)
    out = re.sub(r"(?<!\*)\*(?!\s)(.+?)(?<!\s)\*(?!\*)", r"<em>\1</em>", out)
    return out


def slug(text):
    plain = re.sub(r"<[^>]+>", "", inline(text))
    plain = unicodedata.normalize("NFKD", plain).encode("ascii", "ignore").decode()
    plain = re.sub(r"[^a-zA-Z0-9]+", "-", plain).strip("-").lower()
    return plain or "section"


def split_row(row):
    row = row.strip()
    if row.startswith("|"):
        row = row[1:]
    if row.endswith("|"):
        row = row[:-1]
    return [cell.strip() for cell in row.split("|")]


def is_separator(cells):
    return bool(cells) and all(re.fullmatch(r":?-{2,}:?", c) for c in cells)


def render_table(rows):
    header = split_row(rows[0])
    body = rows[1:]
    if body and is_separator(split_row(body[0])):
        body = body[1:]
    parts = ['<div class="tablewrap"><table class="doc">', "<thead><tr>"]
    parts += ["<th>%s</th>" % inline(c) for c in header]
    parts.append("</tr></thead><tbody>")
    for row in body:
        cells = split_row(row)
        if len(cells) < len(header):
            cells += [""] * (len(header) - len(cells))
        parts.append("<tr>" + "".join("<td>%s</td>" % inline(c) for c in cells) + "</tr>")
    parts.append("</tbody></table></div>")
    return "".join(parts)


def convert(md):
    lines = md.split("\n")
    while lines and not lines[0].strip():
        lines.pop(0)
    # the page's own hero carries the document title and subtitle
    if lines and lines[0].startswith("# "):
        lines.pop(0)
        while lines and not lines[0].strip():
            lines.pop(0)
        if lines and lines[0].startswith("### "):
            lines.pop(0)

    out, toc, used = [], [], set()
    para = []

    def flush():
        if para:
            out.append("<p>" + inline(" ".join(para)) + "</p>")
            para.clear()

    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            flush()
            i += 1
            continue

        if stripped.startswith("```"):
            flush()
            i += 1
            block = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                block.append(lines[i])
                i += 1
            i += 1
            out.append('<pre class="ascii"><code>%s</code></pre>' % esc("\n".join(block)))
            continue

        if stripped == "---":
            flush()
            out.append('<hr class="rule">')
            i += 1
            continue

        heading = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if heading:
            flush()
            level = len(heading.group(1))
            text = heading.group(2).strip()
            tag = {1: "h2", 2: "h3", 3: "h4"}.get(level, "h5")
            ident = slug(text)
            base, n = ident, 2
            while ident in used:
                ident = "%s-%d" % (base, n)
                n += 1
            used.add(ident)
            if tag == "h2":
                toc.append((ident, text))
            out.append('<%s id="%s">%s</%s>' % (tag, ident, inline(text), tag))
            i += 1
            continue

        if stripped.startswith("|"):
            flush()
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(lines[i])
                i += 1
            out.append(render_table(rows))
            continue

        if stripped.startswith(">"):
            flush()
            quoted = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                quoted.append(lines[i].strip().lstrip(">").strip())
                i += 1
            out.append("<blockquote><p>%s</p></blockquote>" % inline(" ".join(quoted)))
            continue

        bullet = re.match(r"^[-*]\s+(.*)$", stripped)
        if bullet:
            flush()
            items = []
            while i < len(lines):
                match = re.match(r"^[-*]\s+(.*)$", lines[i].strip())
                if not match:
                    break
                items.append(match.group(1))
                i += 1
            out.append("<ul>" + "".join("<li>%s</li>" % inline(x) for x in items) + "</ul>")
            continue

        para.append(stripped)
        i += 1

    flush()
    return "\n".join(out), toc


def build(source, out_path):
    with open(source, encoding="utf-8") as fh:
        markdown = fh.read()
    body, toc = convert(markdown)
    toc_html = "<ol>%s</ol>" % "".join(
        '<li><a href="#%s"><span class="n">%d.</span>%s</a></li>' % (ident, n, inline(text))
        for n, (ident, text) in enumerate(toc, 1)
    )
    page = (SHELL
            .replace("__CSS__", CSS)
            .replace("__TOC__", toc_html)
            .replace("__BODY__", body)
            .replace("__SECTIONS__", str(len(toc)))
            .replace("__TABLES__", str(body.count('<table class="doc">'))))
    with open(out_path, "w", encoding="utf-8") as fh:
        fh.write(page)
    print("%s -> %s: %d bytes, %d sections, %d tables"
          % (source, out_path, len(page), len(toc), body.count('<table class="doc">')))


if __name__ == "__main__":
    build(sys.argv[1] if len(sys.argv) > 1 else "The_Astraian_Calendar.md",
          sys.argv[2] if len(sys.argv) > 2 else "calendar.html")
