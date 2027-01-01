#!/usr/bin/env bash
# Builds one editor from its source with our names on it, into DIR/draft or DIR/grid.
# usage: build-engines.sh draft|grid DIR      needs: rust with wasm32-unknown-unknown, trunk, python3, jq
set -euo pipefail
here=$(cd "$(dirname "$0")/.." && pwd); app=$1; out=$2/$app
get() { jq -r ".$app.$1" "$here/engines.json"; }
brand() { jq -r ".$1" "$here/brand.json"; }
# The source at the exact commit, so a moved tag can't change what is built.
fetch() { git init -q "$3"; git -C "$3" fetch -q --depth 1 "https://github.com/storytold/$1" "$2"; git -C "$3" checkout -q FETCH_HEAD; }
name=$(get name); src=$(mktemp -d)
fetch "$name" "$(get commit)" "$src/$name"
if [ -f "$src/$name/craft-i18n.rev" ]; then
  fetch craft-i18n "$(tr -d '[:space:]' < "$src/$name/craft-i18n.rev")" "$src/craft-i18n"
  export CRAFT_I18N_DIR="$src/craft-i18n"
fi
python3 "$here/editors/rebrand.py" "$app" "$src/$name" "$(brand "$app")" "$(brand suite)" ${CRAFT_I18N_DIR:+"$CRAFT_I18N_DIR"}
(cd "$src/$name/apps/$name-web" && trunk build --release --locked)
mkdir -p "$out"; cp -r "$src/$name/dist/web/." "$out/"
for f in LICENSE-MIT LICENSE-APACHE NOTICE ATTRIBUTION.md CHANGES-FROM-ORIGINAL.md; do cp "$src/$name/$f" "$out/"; done
if grep -Eq '(src|href)="/[^/]' "$out/index.html"; then echo "absolute links in $app/index.html"; exit 1; fi
rm -rf "$src"; du -sh "$out"; ls -l "$out"
