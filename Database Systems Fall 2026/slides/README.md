# `slides/` — the deck pipeline

Twenty-four decks, **built from the handout** rather than written beside it.
The handout is the single source: change `parts/`, rebuild, and the slides
follow. Nothing here is edited by hand. A deck edited by hand will silently
drift from the chapter it presents.

```bash
python figures/extract_figures.py         # every TikZ figure to a cropped PDF + PNG
python build_slides.py --all --overview   # 23 chapter decks and the overview
python qa.py                              # static checks
python qa.py --render                     # then render, and LOOK at the sheets
python qa.py --ch 4 9 --render            # just those decks
```

Output: `out/DBS_ChNN_<title>.pptx` and `out/DBS_00_Course_Overview.pptx`,
**1,047 slides** in all (1,027 in the chapter decks, 20 in the overview).
`render/` holds one PNG per slide and a `*_sheet.png` contact sheet per deck,
about 100 MB. It is a by-product, and safe to delete.

## The chain

| Stage | File | What it does |
|---|---|---|
| Parse | `texparse.py` | Reads `parts/*.tex` into chapters, sections, boxes, tables, listings, figures and answers. Resolves `\ref` and page numbers from the master's `.aux` |
| Draw | `dsdeck.py` | The house deck: palette, card styles, chips, code frames, styling for each box type |
| Build | `build_slides.py` | One deck per chapter, in the house grammar; calls `overview.py` with `--overview` |
| Overview | `overview.py` | The first-session deck: the course map, the six parts' questions, the lab, how to start |
| Fix up | `pptxfx.py` | OOXML the library cannot reach: Morph transitions, alt text, decorative flags |
| Figures | `figures/extract_figures.py` | Compiles each `\dsfig` body standalone against `dbshandout.sty`, crops it, rasterises it |
| Maths | `mathrender.py` | LuaLaTeX for inline formulae (`\fd`, `\relation`, algebra), as images |
| Fit | `measure.py` | Measures text with the real font files, because python-pptx cannot autofit |
| Icons | `icons.py` | The handout's Font Awesome glyphs, so each box type has the same icon on screen as in print |
| Check | `qa.py` | Static checks, then renders every slide through PowerPoint into a contact sheet |
| Prose | `scanprose.py` | **The retarget gate.** See below |

## What this course added to the pipeline

The pipeline was copied from *E-Commerce Application Development*. The
changes, and why each was needed:

- **Course macros.** `\relation`, `\relkey`, `\fd`, `\sqlkw`, `\ent` and `\unk`
  are expanded in `texparse.py` and defined again in `mathrender.py`'s
  preamble, because they also appear inside maths. E-Commerce's `\uiel` and
  `\adminpath` were removed from both places.
- **`\unk` takes no argument.** The generic one-argument branch swallowed the
  next group, and *unknown* vanished from the slides that state three-valued
  logic, most of them in Chapter 14. It now has its own branch, checked before the
  generic one.
- **The `R{}` column type**, right-aligned for numbers. `_colspec` did not
  know it, and every measured table using it parsed with its columns shifted.
- **Listings inside list items.** Appendix C's answers put SQL inside
  `\item`, and it arrived on the slide as a placeholder digit.
  `_inline_listings()` now flattens it into inline code: comments dropped,
  whitespace collapsed.
- **`mathrender.py`'s `\_`** is defined to work in maths as well as text. As
  a text-only command it produced a warning per glyph per formula. The log
  reached 204 MB and the Chapter 12 build appeared to hang. The LuaLaTeX call
  now has a 300-second timeout and raises an error instead of waiting forever.
- **`extract_figures.py` deletes stale SVG/PNG files before converting.** It
  used to keep any existing raster, so an edited figure kept its old picture
  on the slide indefinitely.
- **Lexers for SQL, Python and shell only.** PHP, Twig and YAML were dropped.

## `scanprose.py`, and why it exists

A retarget replaces names. It does not replace *descriptions*. Twice in the
series, a deck shipped with the previous course's prose because it never used
a word the retarget searched for: the Algorithms tagline on 23 title slides,
and a hypervisor paragraph in an Algorithms overview.

It happened here too. `overview.py` arrived carrying six E-Commerce cards: a
basket, a payment gateway, and a closing card naming "What E-Commerce Is".
None of the multi-word phrases on the gate's list matched, so **bare words**
(`e-commerce`, `basket`, `gateway`, `catalogue`, `refund`, `shipping`,
`sales tax`) were added to `OTHER`.

```bash
python scanprose.py          # walks the Python with ast: string literals only
python scanprose.py --tex    # and the handout's own prose
```

`ALLOW` admits the handout's legitimate mentions: Appendix F names
*E-Commerce Application Development* as the course downstream, and Appendix
E's advice on books mentions "a catalogue or a bookshop". `F_boundary.tex` is exempt as a whole, because its job
is to talk about the other courses. **Checked against three planted leaks;
it catches all three.** A gate that cannot fail is not a gate.

## Rendering is not optional

`qa.py` without `--render` checks geometry, font sizes, alt text, Morph names,
agenda links and figure coverage from the XML. That is necessary, and it is
not enough. These defects were all found during this build, and none of them
was visible to a static check:

- a page footer reading **"Handout p. 0"** on every slide, because the master
  numbered its whole body in roman numerals;
- Chapter 14's three-valued-logic slides **missing the word *unknown***;
- measured tables with **columns shifted one place**, from the unknown `R{}`
  column type;
- Appendix C answers showing **a bare digit where the SQL should be**;
- the overview's six E-Commerce cards.

Every deck's sheet was looked at after the last rebuild: 24 of 24.

## Branding

Dr. Mustafa Hameed · IUB crest and DIT shield · Department of Information
Technology · BSIT · Fall 2026. The same as the sibling courses, so the series
reads as one. Each part has its own colour, shared by its title slides,
chips and section dividers.
