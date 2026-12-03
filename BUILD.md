# Building the dissertation

Two volumes, one shared style file. The whole chain starts from the Word files in
`source/`: `./build.sh` regenerates the LaTeX, compiles both volumes, copies the PDFs
to the top level and runs the parity check.

| File | What it is |
|---|---|
| `main.tex` | master file of the main volume (front matter, Chapters 1–5, References) |
| `appendices.tex` | master file of the appendices volume (Appendices A–G, References) |
| `hudiss.sty` | page layout, headings, lists, captions, table and reference-list formatting |
| `frontmatter/` | title page, committee approval, acceptance page, copyright, dedication, acknowledgments (fixed files); `abbreviations.tex` and `abstract.tex` (generated) |
| `chapters/` | `ch1_…tex` … `ch5_…tex`, `references.tex` (generated) |
| `appendices/` | title page (fixed file), abbreviations (generated), `appA_…tex` … `appG_…tex`, `references.tex` (generated) |
| `media/` | figures (`figure_2-6.png` = Figure 2.6, …) and the university logo; `media/original/` keeps the two images before their in-image text was corrected |
| `tools/` | `build_tex.py` (Word → LaTeX converter), `check_parity.py` (parity check), `patch_figures.py` (figure text fix) |
| `build/` | intermediate files written by the build (not part of the repository) |

## Compile

With Tectonic (used for the PDFs here; `brew install tectonic`):

    ./build.sh

To compile one volume only, after the generation step:

    tectonic -X compile main.tex --outdir build --keep-intermediates --keep-logs

Tectonic reruns TeX until the table of contents and the lists of figures and
tables are stable, and downloads missing packages on first use. The converter
also calls Tectonic once to measure the tables (`build/measure_<volume>.tex`).

With XeLaTeX (TeX Live / MiKTeX), run the engine three times:

    xelatex main && xelatex main && xelatex main

`hudiss.sty` selects `fontspec` under XeLaTeX/LuaLaTeX and
`fontenc`/`inputenc`/`lmodern` under pdfLaTeX. Only the Tectonic (XeTeX) route
has been compiled; the pdfLaTeX route is untested.

## Editing rules

- Headings, figures and tables are numbered by LaTeX. Cross-references are
  written as `\hyperref[label]{2.6}`: the number is typed, the link is live.
  If a section, figure or table is added or removed in the Word file, the typed
  cross-reference numbers must be updated there as well.
- Citations are plain text, for example `(Yan 2026b)`, `(Getz, Stergiopoulos, et al. 2016)`.
  The reference list is generated from the Word file as hanging paragraphs. There
  is no `.bib` file.
- Tables: a table whose tabular plus caption fits on one page (`MAX_UNBREAKABLE` in
  `tools/build_tex.py`) is a `table` float with the caption underneath; taller tables
  are `longtable`s with the caption on top. Total table widths are in `TABLE_WIDTH`,
  hand-set column proportions in `WIDTH_OVERRIDE`, right-aligned columns in
  `ALIGN_OVERRIDE`, figure widths in `FIG_WIDTH`.
- The fixed front-matter files (`frontmatter/*.tex` except the abbreviation list and
  the abstract, and `appendices/titlepage.tex`) are not generated; the comments in
  them give the line positions of the submitted layout.
- The parity check (`python3 tools/check_parity.py`, run by `build.sh`) compares the
  Word text with the LaTeX source and with the PDF text; its summary is written to
  `parity/summary.txt`.
- `tools/patch_figures.py` needs Pillow and matplotlib (for the DejaVu fonts).
