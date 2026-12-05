#!/usr/bin/env python3
"""Build pantheon.html from Astraia_Pantheon.md.

    python3 build_pantheon.py Astraia_Pantheon.md pantheon.html

The page is self-contained and shares the visual language of index.html and
calendar.html: no external scripts, fonts or network calls. Each `## Name`
section of the markdown is one deity whose `key: value` lines are its fields and
whose paragraphs are the summary shown on the entry. `### Heading` lines inside
a section open the fuller account that follows it, and each heading's
paragraphs are shown beneath it. Each entry also links to its kin: names inside
the parents, consort and mentor fields link to those entries, and the reverse
edges the record only implies — children, siblings, students — are listed
beside them. Portraits are read from portraits/<slug>.webp beside the output; a
deity without one gets a monogram, so the page builds before the portraits
exist. If index.html sits beside the output, each entry also counts the dated
events that name its deity, so the entry can point at its own history on the
timeline. No packages are required.

Rebuild the markdown skeleton from the codex when its roster changes:

    python3 work/roster.py "../Pantheon of the Loom (19thEd).docx" \\
        pantheon_roster.csv --md Astraia_Pantheon.md
"""
import json
import os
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
  --shadow:0 1px 2px rgba(26,24,21,.05),0 10px 30px -18px rgba(26,24,21,.25);
}
* { box-sizing:border-box; }
html { scroll-behavior:smooth; }
body { margin:0; background:var(--bg); color:var(--ink); font:16px/1.62 var(--sans);
  -webkit-font-smoothing:antialiased; }
a { color:inherit; }
button, input, select { font:inherit; color:inherit; }
:focus-visible { outline:2px solid var(--gold); outline-offset:2px; }

/* ---------- hero (shared) ---------- */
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
.hero-stats { display:flex; flex-wrap:wrap; gap:26px 38px; margin-top:26px;
  padding-top:20px; border-top:1px solid rgba(255,255,255,.12); }
.hero-stats div { min-width:74px; }
.hero-stats .v { font:400 21px/1.2 var(--serif); color:#f6efdd; font-variant-numeric:tabular-nums; }
.hero-stats .k { font-size:10.5px; letter-spacing:.13em; text-transform:uppercase;
  color:#959db1; margin-top:3px; }
.doclink { margin:22px 0 0; font-size:13.5px; }
.doclink a { color:#e9dcbd; text-decoration:none; padding-bottom:1px;
  border-bottom:1px solid rgba(233,220,189,.35); }
.doclink a:hover { color:#fff; border-bottom-color:#fff; }

/* ---------- toolbar ---------- */
main { padding:24px 0 70px; }
.toolbar { position:sticky; top:0; z-index:20; background:rgba(243,239,230,.94);
  backdrop-filter:blur(8px); border-bottom:1px solid var(--line); padding:11px 0 9px; }
.toolbar-row { display:flex; gap:9px; flex-wrap:wrap; align-items:center; }
.search { position:relative; flex:1 1 260px; min-width:190px; }
.search input { width:100%; padding:9px 12px 9px 34px; border:1px solid #d4cbb9;
  border-radius:9px; background:#fffdf8; font-size:14px; }
.search svg { position:absolute; left:11px; top:50%; transform:translateY(-50%);
  width:15px; height:15px; fill:none; stroke:#8d8474; stroke-width:1.8; }
select.mode { padding:9px 11px; border:1px solid #d4cbb9; border-radius:9px;
  background:#fffdf8; font-size:13.5px; max-width:220px; }
.ghost { padding:8px 13px; border:1px solid #d4cbb9; border-radius:9px;
  background:transparent; font-size:13px; cursor:pointer; color:var(--muted); }
.ghost:hover { border-color:#a89c84; color:var(--ink); }
.chips { display:flex; flex-wrap:wrap; gap:6px; margin-top:9px; }
.chip { display:inline-flex; align-items:center; gap:7px; padding:4px 11px 4px 9px;
  border:1px solid #d8cfbd; border-radius:999px; background:#fffdf8; font-size:12.5px;
  cursor:pointer; color:#3a352c; }
.chip:hover { border-color:#b3a68c; }
.chip[aria-pressed="true"] { background:#1a1815; border-color:#1a1815; color:#f7f2e6; }
.chip i { width:8px; height:8px; border-radius:2px; background:#999; flex:none; }
.chip span { color:var(--faint); font-variant-numeric:tabular-nums; font-size:11.5px; }
.chip[aria-pressed="true"] span { color:#b9b2a3; }
.hits { font-size:12.5px; color:var(--muted); margin:14px 0 0;
  font-variant-numeric:tabular-nums; }
.hits b { color:var(--ink); font-weight:600; }

/* ---------- card grid ---------- */
.grid { display:grid; grid-template-columns:repeat(auto-fill,minmax(206px,1fr));
  gap:16px; margin-top:16px; padding-bottom:6px; }
.card { display:flex; flex-direction:column; gap:0; padding:0; overflow:hidden;
  text-align:left; cursor:pointer; background:var(--card); border:1px solid var(--line);
  border-radius:13px; box-shadow:var(--shadow); text-decoration:none; }
.card:hover { border-color:#cbbfa4; }
.card:hover .name { color:var(--gold); }
.card .face { aspect-ratio:1/1; }
.card .body { padding:12px 13px 14px; display:flex; flex-direction:column; gap:3px; }
.card .name { font:400 18.5px/1.2 var(--serif); }
.card .epithet { font-size:12.5px; color:var(--muted); }
.card .meta { margin-top:6px; font-size:10.5px; letter-spacing:.1em;
  text-transform:uppercase; color:var(--faint); }
.card .doms { margin-top:5px; font-size:12px; color:#4b4539; line-height:1.45; }

/* ---------- portrait / monogram ---------- */
.face { position:relative; display:grid; place-items:center; overflow:hidden;
  background:radial-gradient(120% 100% at 30% 0%, #f6efdc 0%, #e8dfc8 55%, #ddd2b6 100%); }
.face img { width:100%; height:100%; display:block; object-fit:cover; object-position:50% 22%; }
.face .mono { font:400 42px/1 var(--serif); color:#a98c47; opacity:.8; user-select:none; }
.face .mono.small { font-size:22px; }

/* ---------- entry ---------- */
.crumb { margin:2px 0 18px; font-size:13px; }
.crumb a { text-decoration:none; color:var(--muted); }
.crumb a:hover { color:var(--ink); text-decoration:underline; text-underline-offset:2px; }
.entry { display:grid; grid-template-columns:304px 1fr; gap:30px; align-items:start; }
.entry .portrait { border:1px solid var(--line); border-radius:13px; overflow:hidden;
  box-shadow:var(--shadow); aspect-ratio:1/1; display:grid; }
.entry .portrait .face { width:100%; height:100%; }
.entry h2 { margin:0; font:400 clamp(30px,4vw,40px)/1.1 var(--serif); letter-spacing:.01em; }
.entry .tier { margin:0 0 6px; font-size:10.5px; letter-spacing:.16em;
  text-transform:uppercase; color:var(--gold); }
.entry .epithet { margin:6px 0 0; font:italic 400 17px/1.4 var(--serif); color:var(--muted); }
.doms { display:flex; flex-wrap:wrap; gap:6px; margin:16px 0 0; }
.doms .chip { cursor:pointer; }
.fields { display:grid; grid-template-columns:max-content 1fr; gap:9px 20px;
  margin:22px 0 0; padding:16px 0 0; border-top:1px solid var(--line); font-size:13.5px; }
.fields dt { color:var(--faint); font-size:10.5px; letter-spacing:.09em;
  text-transform:uppercase; padding-top:3px; }
.fields dd { margin:0; color:#3a352c; }
.summary { margin:22px 0 0; padding:18px 20px; background:var(--card);
  border:1px solid var(--line); border-radius:13px; box-shadow:var(--shadow); }
.summary p { margin:0; font-size:15.5px; }
.summary p + p { margin-top:12px; }
.summary .todo { color:var(--faint); font-style:italic; font-size:14.5px; }
.summary .hint { margin-top:8px; font-size:12px; color:var(--faint); }
.summary .eyebrow { margin:0 0 9px; font-size:10.5px; letter-spacing:.16em;
  text-transform:uppercase; color:var(--gold); }
.account { max-width:72ch; }
.account h3 { margin:32px 0 0; font-size:10.5px; letter-spacing:.16em;
  text-transform:uppercase; color:var(--gold); }
.account p { margin:9px 0 0; font-size:15.5px; }
.related { margin:26px 0 0; padding-top:16px; border-top:1px solid var(--line); }
.related .fields { margin:0; padding-top:0; border-top:0; }
.fields a { color:#3a352c; text-decoration:none; border-bottom:1px solid var(--line); }
.fields a:hover { color:var(--gold); border-bottom-color:var(--gold); }
.empty { text-align:center; color:var(--muted); padding:52px 20px; font-size:14.5px; }
.empty b { display:block; font:400 20px/1.3 var(--serif); color:var(--ink); margin-bottom:4px; }
.view[hidden] { display:none; }
mark { background:#f5e2a5; color:inherit; border-radius:2px; padding:0 1px; }

/* ---------- footer ---------- */
.events { margin:16px 0 0; font-size:13px; }
.events.none { color:var(--faint); }
.evlinks { list-style:none; margin:10px 0 0; padding:0; }
.evlinks li { display:grid; grid-template-columns:110px 1fr; gap:12px; align-items:baseline;
  padding:7px 0; border-bottom:1px solid var(--line-soft); font-size:13px; }
.evlinks li:first-child { border-top:1px solid var(--line-soft); }
.evlinks .yr { color:var(--faint); font-size:11.5px; letter-spacing:.03em;
  font-variant-numeric:tabular-nums; }
.evlinks .yr em { display:block; font-style:normal; margin-top:2px;
  font-size:10.5px; letter-spacing:.06em; color:#9a8f7a; }
.evlinks a { color:#3a352c; text-decoration:none; }
.evlinks a:hover { color:var(--gold); text-decoration:underline; text-underline-offset:2px; }
.events a { color:var(--muted); text-decoration:none; padding-bottom:1px;
  border-bottom:1px solid var(--line); }
.events a:hover { color:var(--ink); border-bottom-color:var(--gold); }
footer { border-top:1px solid var(--line); padding:22px 0 54px; color:var(--faint);
  font-size:12.5px; }
footer a { color:var(--muted); }

@media (max-width:760px) {
  .wrap { padding:0 17px; }
  .hero .wrap { padding-top:34px; padding-bottom:26px; }
  .hero-stats { display:grid; grid-template-columns:1fr 1fr; gap:16px 20px; }
  .toolbar { position:static; }
  .grid { grid-template-columns:repeat(auto-fill,minmax(150px,1fr)); gap:12px; }
  .card .name { font-size:16.5px; }
  .entry { grid-template-columns:1fr; gap:20px; }
  .entry .portrait { max-width:320px; }
  .fields { grid-template-columns:1fr; gap:2px 0; }
  .fields dt { padding-top:10px; }
  .evlinks li { grid-template-columns:1fr; gap:2px; }
}
@media print {
  .toolbar, .crumb { display:none; }
  body { background:#fff; }
  .hero { color:#000; background:#fff; border-bottom:2px solid #000; }
  .hero h1, .hero h1 em, .hero-stats .v { color:#000; }
  .lede, .kicker, .kicker-sub, .kicker-byline, .kicker-byline span, .hero-stats .k { color:#333; }
  .card, .summary, .entry .portrait { box-shadow:none; }
  .grid { grid-template-columns:repeat(3,1fr); }
  .card { break-inside:avoid; }
}
"""

SHELL = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Astraia — The Pantheon</title>
<link rel="icon" href="favicon.svg" type="image/svg+xml">
<style>__CSS__</style>
</head>
<body>

<header class="hero">
  <div class="wrap">
    <p class="kicker">Official Timeline of Recorded History</p>
    <p class="kicker-sub">A Standard Chronicle of Recorded Events, Treaties, Successions, and Civilizational Developments of Astraia</p>
    <p class="kicker-byline">Prepared by the College of History and Governance<br><span>Universalis Collegium &middot; Harborlight University &middot; Marinthal City, Reefhaven Commonwealth</span></p>
    <h1 style="margin-top:18px">Astraia <em>— The Pantheon</em></h1>
    <p class="lede">Every god of the Loom in one searchable index: their domains, their
      holy symbols, their households, and a full account of each one's theology,
      iconography and worship — with the portraits made for them.</p>
    <div class="hero-stats">
      <div><div class="v" id="statDeities">—</div><div class="k">Deities</div></div>
      <div><div class="v" id="statTiers">—</div><div class="k">Generations</div></div>
      <div><div class="v" id="statDomains">—</div><div class="k">Domains</div></div>
      <div><div class="v" id="statPortraits">—</div><div class="k">Portraits</div></div>
    </div>
    <p class="doclink">
      <a href="index.html">&larr; Master Timeline</a> &nbsp;&middot;&nbsp;
      <a href="calendar.html">The Astraian Calendar</a>
    </p>
  </div>
</header>

<main>
  <div class="wrap">

    <section class="view" id="view-all">
      <div class="toolbar">
        <div class="toolbar-row">
          <div class="search">
            <svg viewBox="0 0 20 20" aria-hidden="true"><circle cx="9" cy="9" r="6"/>
              <path d="M13.5 13.5 18 18"/></svg>
            <input id="q" type="search" placeholder="Search names, domains, symbols…  (press /)"
                   aria-label="Search the pantheon">
          </div>
          <select class="mode" id="domain" aria-label="Filter by domain">
            <option value="">Any domain</option>
          </select>
          <button class="ghost" id="reset">Reset filters</button>
        </div>
        <div class="chips" id="chips" aria-label="Filter by generation"></div>
      </div>
      <p class="hits" id="hits" aria-live="polite"></p>
      <div class="grid" id="cards"></div>
    </section>

    <section class="view" id="view-deity" hidden>
      <p class="crumb"><a href="#" id="back">&larr; All deities</a></p>
      <div id="entry"></div>
    </section>

  </div>
</main>

<footer>
  <div class="wrap" id="genLine"></div>
</footer>

<script type="application/json" id="data">__DATA__</script>
<script>
(function () {
  "use strict";

  var DATA = JSON.parse(document.getElementById("data").textContent);
  var state = { q: "", tier: "", domain: "" };

  var nf = new Intl.NumberFormat("en-US");
  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text !== undefined && text !== null) e.textContent = text;
    return e;
  }

  function highlight(node, text, q) {
    text = text === null || text === undefined ? "" : String(text);
    if (!q) { node.textContent = text; return; }
    var lower = text.toLowerCase(), ql = q.toLowerCase(), from = 0, i;
    while ((i = lower.indexOf(ql, from)) !== -1) {
      if (i > from) node.appendChild(document.createTextNode(text.slice(from, i)));
      var m = document.createElement("mark");
      m.textContent = text.slice(i, i + ql.length);
      node.appendChild(m);
      from = i + ql.length;
    }
    if (from < text.length) node.appendChild(document.createTextNode(text.slice(from)));
    if (!node.childNodes.length) node.textContent = text;
  }

  // Deity names inside the parents, consort and mentor fields become links to
  // those entries. Matching whole words rather than substrings keeps a shorter
  // name from winning inside a longer one ("Zyri" inside "Zyrion") and leaves
  // the "×" and "&" the fields use untouched.
  var LINKED = { Parents: 1, Consort: 1, Mentor: 1 };
  var BY_NAME = null;
  function nameIndex() {
    if (BY_NAME) return BY_NAME;
    BY_NAME = {};
    DATA.names.forEach(function (pair) { BY_NAME[pair[0].toLowerCase()] = pair[1]; });
    return BY_NAME;
  }

  function linkNames(node, text) {
    var index = nameIndex();
    var start = 0, i = 0, letter = /[A-Za-z]/;
    text = String(text === null || text === undefined ? "" : text);
    while (i < text.length) {
      if (!letter.test(text.charAt(i))) { i += 1; continue; }
      var begin = i;
      while (i < text.length && letter.test(text.charAt(i))) i += 1;
      var slug = index[text.slice(begin, i).toLowerCase()];
      if (!slug) continue;
      if (begin > start) node.appendChild(document.createTextNode(text.slice(start, begin)));
      var a = el("a", null, text.slice(begin, i));
      a.href = "#" + slug;
      a.title = "Open the entry for " + text.slice(begin, i);
      node.appendChild(a);
      start = i;
    }
    if (start < text.length) node.appendChild(document.createTextNode(text.slice(start)));
    if (!node.childNodes.length) node.textContent = text;
  }

  function face(d, small) {
    var box = el("div", "face");
    if (d.img) {
      var img = document.createElement("img");
      img.src = d.img;
      img.alt = "Portrait of " + d.name;
      img.loading = "lazy";
      img.decoding = "async";
      box.appendChild(img);
    } else {
      box.appendChild(el("span", small ? "mono small" : "mono", d.name.charAt(0)));
    }
    return box;
  }

  function matches(d) {
    if (state.tier && d.tier !== state.tier) return false;
    if (state.domain && d.doms.indexOf(state.domain) === -1) return false;
    if (state.q) {
      var hay = [d.name, d.title, d.tier, d.doms.join(" "), d.summary.join(" "),
                 d.sections.map(function (s) { return s.h + " " + s.paras.join(" "); })
                   .join(" "),
                 d.fields.map(function (f) { return f[1]; }).join(" ")]
        .join(" ").toLowerCase();
      if (hay.indexOf(state.q.toLowerCase()) === -1) return false;
    }
    return true;
  }

  function card(d) {
    var a = el("a", "card");
    a.href = "#" + d.slug;
    a.appendChild(face(d, false));
    var body = el("div", "body");
    var name = el("span", "name");
    highlight(name, d.name, state.q);
    body.appendChild(name);
    if (d.title) body.appendChild(el("span", "epithet", d.title));
    var meta = [d.tier].filter(Boolean).join(" · ");
    if (meta) body.appendChild(el("span", "meta", meta));
    if (d.doms.length) body.appendChild(el("span", "doms", d.doms.join(" · ")));
    a.appendChild(body);
    return a;
  }

  function renderGrid() {
    var box = document.getElementById("cards");
    var hits = document.getElementById("hits");
    var shown = DATA.deities.filter(matches);
    box.innerHTML = "";
    if (shown.length === DATA.deities.length && !state.q && !state.tier && !state.domain) {
      hits.textContent = "Showing all " + DATA.deities.length + " deities.";
    } else {
      hits.innerHTML = "<b>" + shown.length + "</b> of " + DATA.deities.length +
        " deities match your filters.";
    }
    if (!shown.length) {
      var empty = el("div", "empty");
      empty.appendChild(el("b", null, "Nothing matches those filters."));
      empty.appendChild(document.createTextNode("Try a different word, or reset the filters."));
      box.appendChild(empty);
      return;
    }
    shown.forEach(function (d) { box.appendChild(card(d)); });
  }

  function renderEntry(d) {
    var box = document.getElementById("entry");
    var wrap = el("div", "entry");
    var left = el("div", "portrait");
    left.appendChild(face(d, false));
    wrap.appendChild(left);

    var right = el("div");
    var tier = [d.tier, d.house].filter(Boolean).join(" · ");
    if (tier) right.appendChild(el("p", "tier", tier));
    var h = el("h2");
    highlight(h, d.name, state.q);
    right.appendChild(h);
    if (d.title) right.appendChild(el("p", "epithet", d.title));

    if (d.doms.length) {
      var doms = el("div", "doms");
      d.doms.forEach(function (name) {
        var chip = el("button", "chip");
        chip.type = "button";
        chip.appendChild(document.createTextNode(name));
        chip.title = "Show every deity with the domain " + name;
        chip.addEventListener("click", function () {
          state.domain = name;
          state.tier = "";
          state.q = "";
          document.getElementById("q").value = "";
          document.getElementById("domain").value = name;
          syncChips();
          location.hash = "";
        });
        doms.appendChild(chip);
      });
      right.appendChild(doms);
    }

    if (d.fields.length) {
      var dl = el("dl", "fields");
      d.fields.forEach(function (pair) {
        dl.appendChild(el("dt", null, pair[0]));
        var dd = el("dd");
        if (LINKED[pair[0]]) linkNames(dd, pair[1]);
        else dd.textContent = pair[1];
        dl.appendChild(dd);
      });
      right.appendChild(dl);
    }

    var summary = el("div", "summary");
    summary.appendChild(el("p", "eyebrow", "In brief"));
    if (d.summary.length) {
      d.summary.forEach(function (text) {
        var p = el("p");
        highlight(p, text, state.q);
        summary.appendChild(p);
      });
    } else {
      summary.appendChild(el("p", "todo", "Summary not yet written."));
      summary.appendChild(el("p", "hint",
        "Add a paragraph under “" + d.name + "” in " + DATA.source + "."));
    }
    right.appendChild(summary);

    if (d.sections.length) {
      var account = el("div", "account");
      d.sections.forEach(function (part) {
        account.appendChild(el("h3", null, part.h));
        part.paras.forEach(function (text) {
          var para = el("p");
          highlight(para, text, state.q);
          account.appendChild(para);
        });
      });
      right.appendChild(account);
    }

    // the reverse edges: what the other entries' fields say about this one
    if (d.related.length) {
      var related = el("div", "related");
      var rel = el("dl", "fields");
      d.related.forEach(function (group) {
        rel.appendChild(el("dt", null, group[0]));
        var dd = el("dd");
        group[1].forEach(function (pair, i) {
          if (i) dd.appendChild(document.createTextNode(", "));
          var a = el("a", null, pair[0]);
          a.href = "#" + pair[1];
          a.title = "Open the entry for " + pair[0];
          dd.appendChild(a);
        });
        rel.appendChild(dd);
      });
      related.appendChild(rel);
      right.appendChild(related);
    }

    // the quotes make the timeline match the whole word, and every event has a
    // thread, so each list item filters the timeline to that thread
    if (d.events) {
      var line = el("p", "events");
      var link = el("a", null, d.events + (d.events === 1
        ? " dated event names " : " dated events name ") + d.name + " \u2192");
      link.href = "index.html?q=" + encodeURIComponent('"' + d.name + '"') + "#timeline";
      link.title = "Search the master timeline for the whole word " + d.name;
      line.appendChild(link);
      right.appendChild(line);

      var list = el("ul", "evlinks");
      d.eventList.forEach(function (ev) {
        var item = el("li");
        var year = el("span", "yr", ev.y);
        if (ev.th) year.appendChild(el("em", null, ev.th));
        item.appendChild(year);
        var a = el("a", null, ev.t);
        if (ev.th) {
          a.href = "index.html?thread=" + encodeURIComponent(ev.th) + "#timeline";
          a.title = "Filter the master timeline to the " + ev.th + " thread";
        } else {
          a.href = "index.html#timeline";
          a.title = "Open the master timeline";
        }
        item.appendChild(a);
        list.appendChild(item);
      });
      right.appendChild(list);
    } else {
      right.appendChild(el("p", "events none", "Not named in the dating record."));
    }

    wrap.appendChild(right);
    box.innerHTML = "";
    box.appendChild(wrap);
  }

  function showView() {
    var slug = decodeURIComponent(location.hash.slice(1));
    var d = null;
    for (var i = 0; i < DATA.deities.length; i++) {
      if (DATA.deities[i].slug === slug) { d = DATA.deities[i]; break; }
    }
    document.getElementById("view-all").hidden = !!d;
    document.getElementById("view-deity").hidden = !d;
    if (d) {
      renderEntry(d);
      document.title = d.name + " — Astraia, the Pantheon";
      window.scrollTo({ top: 0, behavior: "auto" });
    } else {
      renderGrid();
      document.title = "Astraia — The Pantheon";
    }
  }

  function syncChips() {
    document.querySelectorAll("#chips .chip").forEach(function (c) {
      c.setAttribute("aria-pressed", String(state.tier === c.dataset.tier));
    });
  }

  function buildChips() {
    var box = document.getElementById("chips");
    var all = el("button", "chip");
    all.type = "button";
    all.dataset.tier = "";
    all.appendChild(document.createTextNode("All"));
    all.appendChild(el("span", null, String(DATA.deities.length)));
    all.addEventListener("click", function () {
      state.tier = "";
      syncChips();
      renderGrid();
    });
    box.appendChild(all);
    DATA.tiers.forEach(function (tier) {
      var count = DATA.deities.filter(function (d) { return d.tier === tier; }).length;
      var chip = el("button", "chip");
      chip.type = "button";
      chip.dataset.tier = tier;
      chip.setAttribute("aria-pressed", "false");
      chip.appendChild(el("i"));
      chip.appendChild(document.createTextNode(tier));
      chip.appendChild(el("span", null, String(count)));
      chip.addEventListener("click", function () {
        state.tier = state.tier === tier ? "" : tier;
        syncChips();
        renderGrid();
      });
      box.appendChild(chip);
    });
    syncChips();
  }

  function buildDomains() {
    var sel = document.getElementById("domain");
    DATA.domains.forEach(function (name) {
      var o = document.createElement("option");
      o.value = name;
      o.textContent = name;
      sel.appendChild(o);
    });
    sel.addEventListener("change", function () {
      state.domain = sel.value;
      renderGrid();
    });
  }

  var q = document.getElementById("q");
  q.addEventListener("input", function () {
    state.q = q.value.trim();
    renderGrid();
  });

  document.getElementById("reset").addEventListener("click", function () {
    state.q = "";
    state.tier = "";
    state.domain = "";
    q.value = "";
    document.getElementById("domain").value = "";
    syncChips();
    renderGrid();
  });

  document.getElementById("back").addEventListener("click", function (e) {
    if (location.hash === "" || location.hash === "#") {
      e.preventDefault();
      showView();
    }
  });

  document.addEventListener("keydown", function (e) {
    if (e.key === "/" && document.activeElement !== q) {
      if (!document.getElementById("view-all").hidden) {
        e.preventDefault();
        q.focus();
        q.select();
      }
    }
    if (e.key === "Escape") {
      if (document.activeElement === q) {
        q.value = "";
        state.q = "";
        renderGrid();
        q.blur();
      } else if (!document.getElementById("view-all").hidden) {
        if (state.q || state.tier || state.domain) {
          document.getElementById("reset").click();
        }
      } else {
        location.hash = "";
      }
    }
  });

  window.addEventListener("hashchange", showView);

  document.getElementById("statDeities").textContent = nf.format(DATA.deities.length);
  document.getElementById("statTiers").textContent = nf.format(DATA.tiers.length);
  document.getElementById("statDomains").textContent = nf.format(DATA.domains.length);
  document.getElementById("statPortraits").textContent = nf.format(DATA.portraits);
  document.getElementById("genLine").textContent =
    "Generated from " + DATA.source + " · no external scripts, fonts or network calls · " +
    DATA.deities.length + " deities, " + DATA.tiers.length + " generations, " +
    DATA.domains.length + " domains, " + DATA.portraits + " portraits.";

  buildChips();
  buildDomains();
  showView();
})();
</script>
</body>
</html>
"""

# Markdown field -> label on the page. Fields not listed are title-cased.
LABELS = {
    "title": "Title", "tier": "Generation", "rank": "Birth order", "parents": "Parents",
    "consort": "Consort", "house": "House", "office": "Office", "domains": "Domains",
    "symbol": "Holy symbol", "mentor": "Mentor", "corrects": "Corrects",
    "fate": "Fate", "status": "Status", "sex": "Sex",
}
# Fields the page shows outside the detail list, or not at all.
HIDDEN = {"title", "tier", "domains", "portrait"}
FIELD_RE = re.compile(r"^([a-z][a-z ()/%-]*):\s*(.*)$")
DOMAIN_SPLIT = re.compile(r"\s*(?:,|&|\band\b)\s*")


def slugify(text):
    plain = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "-", plain.lower()).strip("-") or "deity"


def split_domains(text):
    return [part for part in (p.strip(" .;") for p in DOMAIN_SPLIT.split(text or "")) if part]


def parse(md):
    """One record per `## Name` section: leading `key: value` lines, then the
    summary paragraphs, then any `### Heading` accounts, where a blank line
    starts a new paragraph and wrapped lines belong together."""
    deities, cur, buf, part = [], None, [], None

    def flush():
        if cur is None or not buf:
            return
        text = " ".join(buf)
        if part is None:
            cur["summary"].append(text)
        else:
            part["paras"].append(text)
        buf.clear()

    for raw in md.split("\n"):
        line = raw.strip()
        if line.startswith("## "):
            flush()
            cur = {"name": line[3:].strip(), "fields": {}, "summary": [],
                   "sections": []}
            deities.append(cur)
            part = None
            continue
        if cur is None or line.startswith("<!--"):
            continue
        if line.startswith("### "):
            flush()
            part = {"h": line[4:].strip(), "paras": []}
            cur["sections"].append(part)
            continue
        if not line:
            flush()
            continue
        match = FIELD_RE.match(line)
        if match and not cur["summary"] and not cur["sections"] and not buf:
            cur["fields"][match.group(1).strip()] = match.group(2).strip()
            continue
        buf.append(line)
    flush()
    return deities


def spelled(pattern, text):
    """The deities a field names, in the order it names them."""
    found = []
    for match in pattern.finditer(text or ""):
        if match.group(1) not in found:
            found.append(match.group(1))
    return found


def relations(records, slugs):
    """The kinship the record only half writes. Azrakel's section names no
    children, but Endara's names both parents, so the edges are also read
    backwards: children, siblings and students are what the *other* entries'
    fields say. Names a deity's own fields already carry are left out, so
    nothing is listed twice on the page."""
    names = [rec["name"] for rec in records]
    ordered = sorted(names, key=len, reverse=True)
    pattern = re.compile(r"\b(%s)\b" % "|".join(re.escape(n) for n in ordered))

    parents, consorts, mentors = {}, {}, {}
    for rec in records:
        fields = rec["fields"]
        parents[rec["name"]] = spelled(pattern, fields.get("parents", ""))
        consorts[rec["name"]] = spelled(pattern, fields.get("consort", ""))
        mentors[rec["name"]] = spelled(pattern, fields.get("mentor", ""))

    related = {}
    for rec in records:
        name = rec["name"]
        own = set(parents[name]) | set(consorts[name]) | set(mentors[name])
        groups = []

        def add(label, people):
            pairs, seen = [], set()
            for other in people:
                if other == name or other in own or other in seen or other not in slugs:
                    continue
                seen.add(other)
                pairs.append([other, slugs[other]])
            if pairs:
                groups.append([label, pairs])

        add("Consort", [r["name"] for r in records if name in consorts[r["name"]]])
        add("Children", [r["name"] for r in records if name in parents[r["name"]]])
        add("Siblings", [r["name"] for r in records
                         if r["name"] != name
                         and set(parents[r["name"]]) & set(parents[name])])
        add("Mentored", [r["name"] for r in records if name in mentors[r["name"]]])
        related[name] = groups
    return related


def load_events(path):
    """The timeline's own searchable event text, read from its embedded data."""
    try:
        with open(path, encoding="utf-8") as fh:
            page = fh.read()
    except OSError:
        return []
    match = re.search(r'<script type="application/json" id="data">(.*?)</script>',
                      page, re.S)
    if not match:
        return []
    try:
        data = json.loads(match.group(1).replace("<\\/", "</"))
    except ValueError:
        return []
    return data.get("events", [])


KEYS = ("event", "peoples", "notes", "source", "era", "thread", "reckoning",
        "written", "writtenEnd", "certainty")


def year_label(ev):
    """The year as the codex writes it, with negative A.S./A.K. as P.A./B.K."""
    start, end = ev.get("written"), ev.get("writtenEnd")
    reckoning = (ev.get("reckoning") or "").strip()
    if not isinstance(start, (int, float)):
        return str(start or "").strip()

    def suffix():
        if start < 0:
            return {"A.S.": "P.A.", "A.K.": "B.K."}.get(reckoning, reckoning)
        return reckoning

    if isinstance(end, (int, float)) and end != start:
        two = "{:,}\u2013{:,} {}".format(int(abs(start)), int(abs(end)), suffix())
        return two.strip()
    number = "{:,}".format(int(abs(start)))
    return (number + " " + suffix()).strip()


def named_events(events, name):
    """The dated events that name this deity, as the timeline's search finds
    them, in date order: what an entry lists under its count."""
    pattern = re.compile(r"\b%s\b" % re.escape(name), re.I)
    found = []
    for ev in events:
        hay = " ".join(str(ev.get(key) or "") for key in KEYS)
        if not pattern.search(hay):
            continue
        found.append({
            "id": ev.get("id"),
            "t": ev.get("event") or "",
            "th": ev.get("thread") or "",
            "y": year_label(ev),
            "when": ev.get("startAS") if isinstance(ev.get("startAS"), (int, float)) else 0,
        })
    found.sort(key=lambda e: (e["when"], e["id"] or 0))
    for ev in found:
        del ev["when"]
    return found


def build(source, out_path):
    with open(source, encoding="utf-8") as fh:
        markdown = fh.read()

    base = os.path.dirname(os.path.abspath(out_path))
    events = load_events(os.path.join(base, "index.html"))
    records = parse(markdown)
    slugs, images = {}, {}
    for rec in records:
        fields = rec["fields"]
        slug = slugify(fields.get("portrait", "").strip() or slugify(rec["name"]))
        slugs[rec["name"]] = slug
        images[rec["name"]] = None
        for ext in ("webp", "jpg", "png"):
            rel = "portraits/%s.%s" % (slug, ext)
            if os.path.exists(os.path.join(base, rel)):
                images[rec["name"]] = rel
                break
    related = relations(records, slugs)

    deities = []
    for rec in records:
        fields = rec["fields"]
        named = named_events(events, rec["name"])
        deities.append({
            "name": rec["name"],
            "slug": slugs[rec["name"]],
            "title": fields.get("title", ""),
            "tier": fields.get("tier", ""),
            "house": fields.get("house", ""),
            "doms": split_domains(fields.get("domains", "")),
            "fields": [[LABELS.get(k, k[:1].upper() + k[1:]), v]
                       for k, v in fields.items() if k not in HIDDEN and v],
            "summary": rec["summary"],
            "sections": rec["sections"],
            "related": related[rec["name"]],
            "events": len(named),
            "eventList": named,
            "img": images[rec["name"]],
        })
    portraits = sum(1 for d in deities if d["img"])

    tiers = []
    for d in deities:
        if d["tier"] and d["tier"] not in tiers:
            tiers.append(d["tier"])
    domains = sorted({dom for d in deities for dom in d["doms"]}, key=str.lower)

    data = {
        "source": os.path.basename(source),
        "deities": deities,
        "names": [[d["name"], d["slug"]] for d in deities],
        "tiers": tiers,
        "domains": domains,
        "portraits": portraits,
    }
    blob = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    page = SHELL.replace("__CSS__", CSS).replace("__DATA__", blob)
    with open(out_path, "w", encoding="utf-8") as fh:
        fh.write(page)

    written = sum(1 for d in deities if d["summary"])
    accounts = sum(1 for d in deities if d["sections"])
    linked = sum(1 for d in deities if d["events"])
    unpainted = [d["slug"] for d in deities if not d["img"]]
    print("%s -> %s: %d bytes, %d deities (%s), %d domains, %d portraits, "
          "%d summaries, %d full accounts, %d linked to the timeline"
          % (source, out_path, len(page.encode("utf-8")), len(deities),
             ", ".join("%s %d" % (t, sum(1 for d in deities if d["tier"] == t))
                       for t in tiers) or "no generations",
             len(domains), portraits, written, accounts, linked))
    if unpainted:
        print("  no portrait yet: %s (a monogram is shown)" % ", ".join(unpainted))


if __name__ == "__main__":
    build(sys.argv[1] if len(sys.argv) > 1 else "Astraia_Pantheon.md",
          sys.argv[2] if len(sys.argv) > 2 else "pantheon.html")
