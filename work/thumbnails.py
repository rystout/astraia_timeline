#!/usr/bin/env python3
"""Write the pantheon's portrait stubs: one small WebP per deity.

    python3 work/thumbnails.py "../Pantheon Portraits" ../portraits
    python3 work/thumbnails.py "../Pantheon Portraits" ../portraits --dry-run

The sources are full-size (about 2.5 MB each) and too heavy to load as a grid, so
each one is downscaled to 720 px and saved as portraits/<slug>.webp beside the
page. The slug list comes from Astraia_Pantheon.md itself (`portrait:` lines), so
the stubs always match what the page asks for.

Source filenames are inconsistent (Kesrin-alt.png, Serayne2.png, Zyri-Court.png,
Vaskrya.jpeg), so a file is matched to a deity by its normalized name: the exact
visit slug first, then an explicit preference below, then the shortest prefix.

Most of the generated art carries a "Made with AI" pill in its top-right corner.
The pill is found by looking for long horizontal runs of near-white,
low-saturation pixels there, and the band it sits in is then cropped away: the
pill is only 5% of the height and beyond the part the page frames, and cropping
leaves real art where inpainting would leave a visible smear. Art without a pill
is cropped not at all, so no portrait loses anything it need not lose.

Requires Pillow. This is one-time tooling; build_pantheon.py needs nothing.
"""
import os
import re
import sys
import unicodedata

from PIL import Image


SIZE = 720
QUALITY = 82
EXTS = (".webp", ".png", ".jpg", ".jpeg")

# Where two files genuinely compete for one deity, name the canonical aspect.
PREFER = {
    "seraphiae": "seraphiae-queen",   # the seated Queen of Solara, not the Bride
    "arkanor": "arkanor-1",           # the seated king, not the exile
    "azharek": "azharek-1",           # the throne, not the Tyrant Court
}


def badge_box(im):
    """The 'Made with AI' pill, found as long bright runs in the top-right."""
    w, h = im.size
    scale = max(w / 1024.0, 0.5)
    px = im.load()
    runs = {}
    for y in range(int(4 * scale), min(int(92 * scale), int(h * 0.12))):
        best = run = 0
        start = best_start = 0
        for x in range(int(w * 0.70), w):
            r, g, b = px[x, y]
            if min(r, g, b) > 220 and max(r, g, b) - min(r, g, b) < 26:
                if run == 0:
                    start = x
                run += 1
                if run > best:
                    best, best_start = run, start
            else:
                run = 0
        if best > int(w * 0.12):
            runs[y] = (best_start, best_start + best)
    if len(runs) < 6:
        return None
    ys = sorted(runs)
    left = min(v[0] for v in runs.values())
    right = max(v[1] for v in runs.values())
    return (left, ys[0], right, ys[-1] + 1)


def strip_badge(im):
    """Crop the band holding the pill; returns the image and the box it had."""
    box = badge_box(im)
    if box is None:
        return im, box
    left, top, right, bottom = box
    cut = min(im.size[1] - 40, bottom + 8)
    return im.crop((0, cut, im.size[0], im.size[1])), box


def slugify(name):
    plain = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "-", plain.lower()).strip("-")


def deities(md_path):
    slugs = []
    with open(md_path, encoding="utf-8") as fh:
        for line in fh:
            match = re.match(r"portrait:\s*(\S+)", line.strip())
            if match:
                slugs.append(slugify(match.group(1)))
    return slugs


def sources(folder):
    found = {}
    for name in sorted(os.listdir(folder)):
        stem, ext = os.path.splitext(name)
        if ext.lower() not in EXTS:
            continue
        found.setdefault(slugify(stem), os.path.join(folder, name))
    return found


def pick(slug, found):
    """A file belongs to the deity whose slug it starts with, at a word break:
    `serayne2` counts for Serayne, `zyri-court` for Zyri, `azyrra` for Azyrra.
    Returns that file's key, which is also its normalized name."""
    preferred = PREFER.get(slug)
    candidates = [s for s in found if s.startswith(slug) and not s[len(slug):len(slug) + 1].isalpha()]
    candidates.sort(key=lambda s: (s != slug, s != preferred, len(s), s))
    return candidates[0] if candidates else None


def main(argv):
    positional = [a for a in argv[1:] if not a.startswith("--")]
    dry = "--dry-run" in argv
    if len(positional) < 2:
        print(__doc__.strip())
        return 1
    source_dir, out_dir = positional[0], positional[1]
    md = positional[2] if len(positional) > 2 else "Astraia_Pantheon.md"
    found = sources(source_dir)
    slugs = deities(md)
    plan, waiting = [], []
    for slug in slugs:
        match = pick(slug, found)
        (plan if match else waiting).append((slug, match))

    if "--todo" in argv:
        for slug, _ in waiting:
            print("waiting for art: %-10s drop %s.png in the source folder"
                  % (slug, slug.capitalize()))
        print("%d of %d deities have art" % (len(plan), len(slugs)))
        return 0

    os.makedirs(out_dir, exist_ok=True)
    written = 0
    for slug, match in waiting:
        print("  no source        %s" % slug)
    for slug, match in plan:
        source = found[match]
        target = os.path.join(out_dir, slug + ".webp")
        if dry:
            print("  %-24s <- %s" % (slug, os.path.basename(source)))
            continue
        with Image.open(source) as im:
            im, box = strip_badge(im.convert("RGB"))
            im.thumbnail((SIZE, SIZE))
            im.save(target, "WEBP", quality=QUALITY, method=6)
        size = os.path.getsize(target) / 1024
        print("  %-24s <- %-30s %5.0f KB  %s"
              % (slug, os.path.basename(source), size,
                 "badge removed %s" % (box,) if box else ""))
        written += 1

    if not dry:
        total = sum(os.path.getsize(os.path.join(out_dir, f))
                    for f in os.listdir(out_dir) if f.endswith(".webp")) / 1024
        print("%d stubs written to %s, %.0f KB total" % (written, out_dir, total))
        if waiting:
            print("waiting for art: %s — drop each full-size file in the source"
                  " folder and run this again" % ", ".join(s for s, _ in waiting))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
