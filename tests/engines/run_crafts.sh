#!/usr/bin/env bash
# Opens each sample in WordCraft / GridCraft from the command line and saves it again.
set -u
samples=$1 out=$2 word=$3 grid=$4; mkdir -p "$out"
"$grid" --help; "$grid" run --help
timeout 180 "$word" run --file "$samples/complex.docx" --save "$out/complex.docx" || echo "wordcraft exit $?"
for n in base.xlsx powerquery.xlsx macros.xlsm; do
  timeout 180 "$grid" run --file "$samples/$n" --out "$out/$n" \
    || timeout 180 "$grid" run "$samples/$n" --out "$out/$n" \
    || timeout 180 "$grid" run --file "$samples/$n" --save "$out/$n" \
    || echo "$n: gridcraft exit $?"
done
for n in complex.docx base.xlsx powerquery.xlsx macros.xlsm; do [ -s "$out/$n" ] && echo "$n: saved" || echo "$n: NOT SAVED"; done
