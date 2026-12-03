#!/bin/sh
# Regenerate the LaTeX from the Word files, compile both volumes, copy the PDFs to the
# project root, run the parity check.
set -e
cd "$(dirname "$0")"
mkdir -p build parity
python3 tools/build_tex.py                 # docx -> chapters/, appendices/, frontmatter/, media/
for v in main appendices; do
  tectonic -X compile "$v.tex" --outdir build --keep-intermediates --keep-logs
done
cp build/main.pdf dissertation_MAIN_FINAL.pdf
cp build/appendices.pdf dissertation_APPENDICES_FINAL.pdf
python3 tools/check_parity.py | tee parity/summary.txt
cp build/parity_main.json build/parity_app.json parity/
cp build/expected_numbers_main.json build/expected_numbers_app.json parity/
cp build/measure_main_heights.json build/measure_app_heights.json parity/
