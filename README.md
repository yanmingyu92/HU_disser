# HU_disser — source of the dissertation

Source of *Advancing Statistical Programming Automation in Clinical Trials Through
Graph-Constrained AI* (Ph.D. dissertation, Harrisburg University of Science and
Technology, 2026; Appendix D, "Dissertation Source").

| Folder / file | Content |
|---|---|
| `source/` | the Word files of the two volumes — the editing source of the text |
| `main.tex`, `appendices.tex`, `hudiss.sty` | master files and the style file of the LaTeX build |
| `chapters/`, `appendices/`, `frontmatter/`, `media/` | the LaTeX files generated from the Word files, and the figures |
| `tools/` | converter (`build_tex.py`), parity check (`check_parity.py`), figure patch (`patch_figures.py`) |
| `build.sh` | regenerates the LaTeX from the Word files, compiles both volumes, runs the parity check |
| `dissertation_MAIN_FINAL.pdf`, `dissertation_APPENDICES_FINAL.pdf` | the compiled volumes |

## Related repositories (Appendix D)

| Component | Repository |
|---|---|
| GxP-Agent | <https://github.com/yanmingyu92/gxp-agent> |
| ClinAgent | <https://github.com/yanmingyu92/ClinAgent> |
| CDISC-Bench | <https://github.com/yanmingyu92/cdisc-bench> |
| CAVE-Onc | <https://github.com/yanmingyu92/CAVE-Onc-Benchmark> |
| Synthetic data (JSCDM) | <https://github.com/yanmingyu92/synethetic_data> |
| Workflow engine (JMIR) | <https://github.com/yanmingyu92/csp-workflow-engine> |

## Build

Needs [Tectonic](https://tectonic-typesetting.github.io/), `pandoc`, `pdftotext`
(poppler) and Python 3:

    ./build.sh

The script regenerates `chapters/`, `appendices/app*.tex`, the abbreviation lists,
the abstract and the reference lists from `source/`, compiles both volumes into
`build/`, copies the PDFs to the top level and checks the PDF text against the
Word files (summary in `parity/summary.txt`). See `BUILD.md` for details.

## Editing

Text is edited in the Word files only; the LaTeX files are generated.
