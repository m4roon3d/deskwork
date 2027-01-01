#!/usr/bin/env bash
# Opens each sample in ONLYOFFICE Document Builder (the real editor code, no screen), makes one small edit, saves.
set -u
samples=$1 out=$2 builder=$3; mkdir -p "$out"
bin=$(find "$builder" -type f \( -name docbuilder -o -name documentbuilder \) -perm -u+x | head -1)
[ -n "$bin" ] || { echo "Document Builder program not found"; exit 1; }
for f in "$samples"/*; do
  n=$(basename "$f"); ext=${n##*.}
  case $ext in
    docx) edit='var p=Api.CreateParagraph();p.AddText("Edited by the test.");Api.GetDocument().Push(p);' ;;
    *)    edit='Api.GetActiveSheet().GetRange("H1").SetValue("edited");' ;;
  esac
  printf 'builder.OpenFile("%s", "");\n%s\nbuilder.SaveFile("%s", "%s");\nbuilder.CloseFile();\n' "$f" "$edit" "$ext" "$out/$n" > "$out/$n.docbuilder"
  ( cd "$(dirname "$bin")" && LD_LIBRARY_PATH=. timeout 180 "$bin" "$out/$n.docbuilder" ) || echo "$n: builder exit $?"
  [ -s "$out/$n" ] && echo "$n: saved" || echo "$n: NOT SAVED"
done
run() { ( cd "$(dirname "$bin")" && LD_LIBRARY_PATH=. timeout 300 "$bin" "$1" ); }
printf 'builder.OpenFile("%s", "");\nbuilder.SaveFile("pdf", "%s");\nbuilder.CloseFile();\n' "$samples/complex.docx" "$out/complex.pdf" > "$out/pdf.docbuilder"; run "$out/pdf.docbuilder"
[ -n "${4:-}" ] && { echo "== large workbook"; printf 'builder.OpenFile("%s", "");\nApi.GetActiveSheet().GetRange("H1").SetValue("edited");\nbuilder.SaveFile("xlsx", "%s");\nbuilder.CloseFile();\n' "$4" "$out/../large-onlyoffice.xlsx" > "$out/large.docbuilder"; time run "$out/large.docbuilder"; }
