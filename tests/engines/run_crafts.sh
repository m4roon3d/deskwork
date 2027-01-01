#!/usr/bin/env bash
# Opens each sample in WordCraft / GridCraft from the command line, makes one small edit, saves.
set -u
samples=$1 out=$2 word=$3 grid=$4; mkdir -p "$out"
echo "== commands"; "$word" commands --search insert 2>&1 | head -40; "$word" commands --search text 2>&1 | head -40
"$grid" commands --search cell 2>&1 | head -60; "$grid" commands --search value 2>&1 | head -30
echo "== save"
timeout 180 "$word" run --file "$samples/complex.docx" --save "$out/complex.docx" || echo "wordcraft exit $?"
for n in base.xlsx powerquery.xlsx macros.xlsm; do
  timeout 180 "$grid" run --in "$samples/$n" --out "$out/$n" --quiet || echo "$n: gridcraft exit $?"
done
for n in complex.docx base.xlsx powerquery.xlsx macros.xlsm; do [ -s "$out/$n" ] && echo "$n: saved" || echo "$n: NOT SAVED"; done
echo "== GridCraft's own check"; "$grid" check "$samples/base.xlsx" "$samples/powerquery.xlsx" "$samples/macros.xlsm" 2>&1 | head -60
