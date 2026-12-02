# Deity portraits

`build_pantheon.py` looks here for one image per deity, named after the deity's
slug — the `portrait:` line of their section in `../Astraia_Pantheon.md`:

```
portraits/kairon.webp      ## Kairon
portraits/seraphiae.webp    ## Seraphiae
```

A slug comes from the deity's name: lower-case, accents stripped, anything else
turned into `-` (`Oikos Timēs kai Phylakēs` → `oikos-times-kai-phylakes`). The
generator looks for `.webp`, then `.jpg`, then `.png`; a deity with no file gets
a monogram on the page, so the page builds fine before the portraits are added.

## Waiting for art

Three deities have no art yet, so they show a monogram: **Elowen**, **Valthor**
and **Nekyra**, the Lost Household. Nothing needs to change in code when their
portraits arrive — drop each full-size file in the source folder under the
deity's name and run the two commands below:

```
../Pantheon Portraits/Elowen.png    → portraits/elowen.webp
../Pantheon Portraits/Valthor.png   → portraits/valthor.webp
../Pantheon Portraits/Nekyra.png    → portraits/nekyra.webp
```

```sh
python3 work/thumbnails.py "../Pantheon Portraits" portraits --todo   # what is still missing
python3 work/thumbnails.py "../Pantheon Portraits" portraits          # write the stubs
python3 build_pantheon.py                                             # rebuild the page
```

`--todo` lists the deities the source folder cannot yet cover; a normal run
prints the same list at the end. The name is matched loosely, so `Elowen.png`,
`Elowen-2.png`, `elowen.jpg` and `Elowen-alt.png` all reach Elowen.

## Size

The sources in `../Pantheon Portraits/` are full-size (about 2.5 MB each), which
is too heavy to load as a grid. Downscale once, then commit the result — Pages
serves what is committed, so the stub is the artifact:

```sh
python3 work/thumbnails.py "../Pantheon Portraits" portraits
```

That writes every stub at 720 px and about 60 KB — roughly 2.5 MB for the whole
pantheon — and the page loads them lazily, one per visible card. Keep the
full-size originals out of this repository; they are the art source, not the
published file.

## The "Made with AI" pill

Most of the generated art carries a pill in its top-right corner. `thumbnails.py`
looks for long runs of near-white pixels there and, when it finds the pill, crops
away the thin band that holds it: the pill sits in the top 5%, well above the part
the page frames, and cropping keeps real art where inpainting leaves a visible
smear. Art without a pill is not cropped at all. The script names which stubs it
treated, so a re-render shows up as a change in that list.
