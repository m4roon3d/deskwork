#!/usr/bin/env bash
# Downloads the official WordCraft and GridCraft web builds named in engines.json into DIR/draft and DIR/grid, unchanged.
set -euo pipefail
dir=$1; rm -rf "$dir"; mkdir -p "$dir/dl"
get() {
  gh release download "v$3" -R "storytold/$2" -p "$2-web-$3.zip" -D "$dir/dl"
  unzip -q "$dir/dl/$2-web-$3.zip" -d "$dir/dl/$2"
  cp -r "$(dirname "$(find "$dir/dl/$2" -name index.html -printf '%d %p\n' | sort -n | head -1 | cut -d' ' -f2-)")" "$dir/$1"
  for f in LICENSE-APACHE ATTRIBUTION.md; do [ -s "$dir/$1/$f" ] || { echo "$2: $f is missing"; exit 1; }; done
  sha256sum "$dir/dl/$2-web-$3.zip"
}
get draft wordcraft "$(jq -r .wordVersion engines.json)"
get grid gridcraft "$(jq -r .gridVersion engines.json)"
rm -rf "$dir/dl"
