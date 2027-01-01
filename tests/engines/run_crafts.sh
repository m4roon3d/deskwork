#!/usr/bin/env bash
# Opens each sample in WordCraft / GridCraft from the command line, makes one small edit, saves.
set -u
samples=$1 out=$2 word=$3 grid=$4; mkdir -p "$out"
echo "== WordCraft commands"; "$word" commands 2>&1 | grep -iE "insert|type" | head -40
echo "== save"
d=$samples/complex.docx; done=
for c in text.insert insert.text edit.insertText edit.insert_text type.text text.type edit.type; do
  timeout 180 "$word" run --file "$d" --cmd "$c={\"text\":\"Edited by the test.\"}" --save "$out/complex.docx" && { echo "wordcraft edit: $c"; done=1; break; }
done
[ -n "$done" ] || timeout 180 "$word" run --file "$d" --save "$out/complex.docx"
timeout 180 "$word" convert "$d" "$out/complex.pdf"
for n in base.xlsx powerquery.xlsx macros.xlsm; do
  timeout 180 "$grid" run --in "$samples/$n" --cmd 'cell.set={"cell":"H1","input":"edited"}' --out "$out/$n" --quiet || echo "$n: gridcraft exit $?"
done
[ -n "${5:-}" ] && { echo "== large workbook"; time timeout 300 "$grid" run --in "$5" --cmd 'cell.set={"cell":"H1","input":"edited"}' --out "$out/../large-craft.xlsx" --quiet; }
for n in complex.docx base.xlsx powerquery.xlsx macros.xlsm; do [ -s "$out/$n" ] && echo "$n: saved" || echo "$n: NOT SAVED"; done
