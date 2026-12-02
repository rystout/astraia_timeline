#!/usr/bin/env python3
"""Extract the pantheon roster from the Pantheon of the Loom .docx.

    python3 work/roster.py "../Pantheon of the Loom (19thEd).docx" pantheon_roster.csv
    python3 work/roster.py "..." pantheon_roster.csv --md Astraia_Pantheon.md
    python3 work/roster.py "..." --tables      # dump every table and exit

The codex states a deity's roster facts in several places, and this script reads
all of them: the master roster table (Deity / Domains / Holy Symbol /
Affiliation), the rank tables for each generation, the office table (Deity /
Office / Status), the kin tables, the "Holy Symbol of X" headings of Part
Fifteen, and the inline stat lines under a deity's section heading ("Domains:
Dominion, Fear Holy Symbol: ...").

Fields the codex leaves unstated stay blank rather than guessed, so the gaps are
visible when the CSV is curated by hand. WordprocessingML is read directly, so
no packages are needed. The CSV is a working base, not a published file: the
page itself is built from Astraia_Pantheon.md.
"""
import csv
import os
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# Part heading -> tier, most specific first. The tables themselves never state
# a deity's rank, so the part a section sits in is the only witness.
TIERS = [
    ("FIRST GODDESS", "First Goddess"),
    ("FOUR ELDERS", "Elder"),
    ("TWO BROTHERS", "Brother"),
    ("THE CONSORTS", "Consort"),
    ("THE FIRSTBORN", "Firstborn"),
    ("THE EQUILIBRANTS", "Equilibrant"),
    ("LOST HOUSEHOLD", "Lost Household"),
    ("THE SECONDBORN", "Secondborn"),
]
TIER_ORDER = [tier for _, tier in TIERS]

# Roster-table header cell -> field. Unmapped columns (Notes, Type, Cycle,
# Era, Corrects' neighbours) are ignored on purpose.
COLUMNS = {
    "name": "name", "deity": "name", "equilibrant": "name",
    "sex": "sex",
    "rank": "rank", "birth order": "rank",
    "consort of": "consort",
    "parents": "parents", "parentage": "parents",
    "domains": "domains", "domain": "domains",
    "holy symbol": "symbol", "symbol": "symbol",
    "affiliation": "house",
    "office / status": "office", "office": "office",
    "mentor(s)": "mentor", "first teacher": "mentor",
    "corrects": "corrects",
    "fate": "fate",
    "status": "status",
}

# Inline stat labels, longest first so "Holy Symbol" wins over "Symbol".
LABELS = ["holy symbol", "domains", "domain", "fate", "status", "titles", "title"]
LABEL_RE = re.compile(r"\b(%s)\s*:" % "|".join(re.escape(x) for x in LABELS), re.I)

FIELDS = ["title", "sex", "rank", "parents", "consort", "house", "office",
          "domains", "symbol", "mentor", "corrects", "fate", "status"]
CSV_COLUMNS = ["order", "tier", "name"] + FIELDS + ["portrait", "part", "sources"]
MD_FIELDS = ["title", "tier", "rank", "parents", "consort", "house", "office",
             "domains", "symbol", "mentor", "corrects", "fate", "status"]


def norm(text):
    return re.sub(r"\s+", " ", text or "").strip()


def slug(name):
    plain = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "-", plain.lower()).strip("-") or "deity"


def para_text(el):
    parts = []
    for node in el.iter():
        if node.tag == W + "t":
            parts.append(node.text or "")
        elif node.tag in (W + "tab", W + "br"):
            parts.append(" ")
    return norm("".join(parts))


def style_of(el):
    ppr = el.find(W + "pPr")
    if ppr is None:
        return ""
    ps = ppr.find(W + "pStyle")
    return ps.get(W + "val") if ps is not None else ""


def table_rows(el):
    rows = []
    for tr in el.findall(W + "tr"):
        rows.append([norm(" ".join(p for p in (para_text(p) for p in tc.findall(W + "p"))
                              if p)) for tc in tr.findall(W + "tc")])
    return rows


def walk(docx_path):
    """Document order: ('p', style, text) and ('tbl', None, rows) records."""
    with zipfile.ZipFile(docx_path) as pkg:
        body = ET.fromstring(pkg.read("word/document.xml")).find(W + "body")
    for el in body:
        if el.tag == W + "p":
            text = para_text(el)
            if text:
                yield ("p", style_of(el), text)
        elif el.tag == W + "tbl":
            yield ("tbl", "", table_rows(el))


def tier_of(part):
    upper = (part or "").upper()
    for needle, tier in TIERS:
        if needle in upper:
            return tier
    return ""


def inline_fields(text):
    """Split 'Domains: A, B Holy Symbol: C Fate: D' into fields."""
    found, labels = {}, list(LABEL_RE.finditer(text))
    for i, m in enumerate(labels):
        end = labels[i + 1].start() if i + 1 < len(labels) else len(text)
        label = m.group(1).lower()
        if label in ("domain", "domains"):
            label = "domains"
        elif label in ("title", "titles"):
            label = "title"
        value = norm(text[m.end():end]).rstrip(" ;,.")
        if value and label not in found:
            found[label] = value
    return found


def collect(docx_path):
    """Split the document into deity sections and the tables between them."""
    part, section = "", None
    sections, tables = [], []
    for kind, style, payload in walk(docx_path):
        if kind == "tbl":
            tables.append({"part": part, "rows": payload})
            continue
        if style.startswith("Heading2"):
            part, section = payload, None
        elif style.startswith("Heading3"):
            section = {"part": part, "heading": payload, "paras": []}
            sections.append(section)
        elif style.startswith("Heading"):
            continue
        elif section is not None:
            section["paras"].append(payload)
    return sections, tables


def split_heading(heading, names):
    """Return (name, epithet) when a heading names a deity, else (None, None)."""
    for name in names:
        if heading == name:
            return name, ""
        if heading.startswith(name) and heading[len(name)] in ",: ":
            return name, heading[len(name):].lstrip(" ,:")
    match = re.match(r"^([A-Z][\w’'\-]+),\s+(?:the\s+)?(?:Lord|Lady|[Gg]od|[Gg]oddess)\b",
                     heading)
    if match:
        return match.group(1), heading[match.end(1):].lstrip(" ,")
    return None, None


def read_rows(docx_path, dump=False):
    sections, tables = collect(docx_path)
    if dump:
        for i, tbl in enumerate(tables):
            print("--- table %d: %d rows" % (i + 1, len(tbl["rows"])))
            for row in tbl["rows"]:
                print("   | " + " | ".join(c[:60] for c in row))
        return []

    records, by_name, order = [], {}, 0

    def add(name, part, source, fields):
        nonlocal order
        name = norm(name)
        if not name:
            return None
        rec = by_name.get(name.lower())
        if rec is None:
            order += 1
            rec = {"name": name, "order": order, "tier": tier_of(part),
                   "part": part, "sources": source}
            by_name[name.lower()] = rec
            records.append(rec)
        elif source not in rec["sources"]:
            rec["sources"] = rec["sources"].rstrip(";") + "; " + source
        for key, value in fields.items():
            if value and not rec.get(key):
                rec[key] = value
        return rec

    # 1. Every table that names deities: the master roster, the rank tables,
    #    the office table, the kin tables, the mentors' table.
    for tbl in tables:
        rows = tbl["rows"]
        if len(rows) < 2:
            continue
        keys = [COLUMNS.get(c.lower().strip(), "") for c in rows[0]]
        if "name" not in keys:
            continue
        if not any(k and k != "name" for k in keys):
            continue
        for row in rows[1:]:
            fields = {k: v for k, v in zip(keys, row) if k and k != "name" and v}
            name = next((v for k, v in zip(keys, row) if k == "name"), "")
            add(name, tbl["part"], "table", fields)

    # 2. Part Fifteen's "Holy Symbol of X" headings name every deity the
    #    tables may have missed. The Loom and the Oikoi have symbols but are
    #    not gods, so they are excluded here.
    for section in sections:
        if not section["heading"].lower().startswith("holy symbol of "):
            continue
        name = section["heading"][len("Holy Symbol of "):]
        if name.lower().startswith(("the ", "oikos ")) or "oikos" in name.lower():
            continue
        add(name, section["part"], "symbol heading", {})

    # 3. Section headings name a deity and give its epithet; their prose
    #    states the stat fields inline.
    names = sorted(by_name.values(), key=lambda r: -len(r["name"]))
    names = [r["name"] for r in names]
    seen_sections = set()
    for section in sections:
        if section["heading"].lower().startswith("holy symbol of "):
            continue
        name, epithet = split_heading(section["heading"], names)
        if not name:
            continue
        fields = {"title": epithet} if epithet else {}
        for text in section["paras"]:
            for key, value in inline_fields(text).items():
                fields.setdefault(key, value)
        rec = add(name, section["part"], "section", fields)
        if not rec:
            continue
        # the first section that gives a deity an account is where its part is
        if name.lower() not in seen_sections:
            seen_sections.add(name.lower())
            rec["part"] = section["part"]
        if not rec.get("tier"):
            rec["tier"] = tier_of(section["part"])

    for rec in records:
        rec["portrait"] = slug(rec["name"])
        rec.setdefault("tier", "")
    records.sort(key=lambda r: (TIER_ORDER.index(r["tier"]) if r["tier"] in TIER_ORDER
                                else len(TIER_ORDER), r["order"]))
    return records


def write_csv(rows, path):
    with open(path, "w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(fh, CSV_COLUMNS, extrasaction="ignore")
        writer.writeheader()
        for i, rec in enumerate(rows, 1):
            row = {c: rec.get(c, "") for c in CSV_COLUMNS}
            row["order"] = i
            writer.writerow(row)


FIELD_LINE = re.compile(r"^[a-z][a-z ()/%-]*:")


def existing_summaries(path):
    """name (lower-case) -> the prose lines already written under its fields."""
    try:
        with open(path, encoding="utf-8") as fh:
            text = fh.read()
    except OSError:
        return {}
    out, cur, body, fields = {}, None, [], True
    for raw in text.split("\n"):
        line = raw.strip()
        if line.startswith("## "):
            if cur is not None:
                out[cur] = body
            cur, body, fields = line[3:].strip().lower(), [], True
            continue
        if cur is None:
            continue
        if fields and (not line or FIELD_LINE.match(line)):
            continue
        fields = False
        body.append(raw.rstrip())
    if cur is not None:
        out[cur] = body
    for name in out:
        while out[name] and not out[name][0]:
            out[name].pop(0)
        while out[name] and not out[name][-1]:
            out[name].pop()
    return out


def write_md(rows, path):
    kept = existing_summaries(path)
    lines = [
        "# Astraia — The Pantheon",
        "",
        "A searchable index of the gods of Astraia: each deity's domains, holy symbol",
        "and basic theology, with their portrait. The full accounts are in *Pantheon of",
        "the Loom* (19th ed.); this file is the summary the page is built from.",
        "",
        "<!-- One `## Name` section per deity. A `key: value` line is a field:",
        "     `tier` groups the deity among the Elders, Consorts, Firstborn and so on;",
        "     `domains` becomes the searchable chips; `portrait` names a file in",
        "     portraits/. The paragraphs under the fields are the summary shown on the",
        "     page: a blank line starts a new paragraph, and wrapped lines belong",
        "     together. Fields the skeleton leaves out are simply not shown. -->",
    ]
    tier = None
    for rec in rows:
        if rec["tier"] != tier:
            tier = rec["tier"]
            lines += ["", "<!-- %s -->" % (tier or "Unassigned")]
        lines += ["", "## " + rec["name"]]
        for field in MD_FIELDS:
            if rec.get(field):
                lines.append(field + ": " + rec[field])
        lines.append("portrait: " + rec["portrait"])
        # summaries are written by hand, so keep them across regenerations
        summary = kept.get(rec["name"].lower()) or []
        if summary:
            lines.append("")
            lines += summary
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines).rstrip() + "\n")
    return sum(1 for rec in rows if kept.get(rec["name"].lower()))


def main(argv):
    positional = [a for a in argv[1:] if not a.startswith("--")]
    flags = [a for a in argv[1:] if a.startswith("--")]
    if not positional:
        print(__doc__.strip())
        return 1
    rows = read_rows(positional[0], dump="--tables" in flags)
    if "--tables" in flags:
        return 0

    out = positional[1] if len(positional) > 1 else "pantheon_roster.csv"
    write_csv(rows, out)

    def filled(field):
        return sum(1 for r in rows if r.get(field))

    counts = ", ".join("%s %d" % (t, sum(1 for r in rows if r["tier"] == t))
                       for t in TIER_ORDER if any(r["tier"] == t for r in rows))
    print("%s -> %s: %d deities" % (positional[0], out, len(rows)))
    print("  %s%s" % (counts, "; unranked %d" % sum(1 for r in rows if not r["tier"])))
    print("  filled: domains %d, symbol %d, house %d, office %d, title %d, kin %d, "
          "mentor %d, corrects %d"
          % (filled("domains"), filled("symbol"), filled("house"), filled("office"),
             filled("title"), filled("parents") + filled("consort"),
             filled("mentor"), filled("corrects")))

    if "--md" in flags and argv.index("--md") + 1 < len(argv):
        md_path = argv[argv.index("--md") + 1]
        kept = write_md(rows, md_path)
        print("  wrote %s (%d sections, %d summaries kept)"
              % (md_path, len(rows), kept))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
