#!/usr/bin/env bash
# Fetches a WordCraft/GridCraft release and prints the path of its command-line program, building it if the release has none.
set -eu
name=$1 dir=$2; mkdir -p "$dir"
tag=$(gh release view -R "storytold/$name" --json tagName -q .tagName)
echo "$name $tag" >> "$dir/versions.txt"
gh release download "$tag" -R "storytold/$name" -p "$name-*-linux-x86_64.tar.gz" -D "$dir" --clobber 1>&2
mkdir -p "$dir/$name" && tar xzf "$dir/$name"-*-linux-x86_64.tar.gz -C "$dir/$name"
bin=$(find "$dir/$name" -type f -path '*/bin/*' -name "$name-cli" | head -1)
if [ -z "$bin" ]; then
  git clone --depth 1 -b "$tag" "https://github.com/storytold/$name" "$dir/$name-src" 1>&2
  ( cd "$dir/$name-src" && cargo build --release -p "$name-cli" ) 1>&2
  bin=$dir/$name-src/target/release/$name-cli
fi
chmod +x "$bin"; realpath "$bin"
