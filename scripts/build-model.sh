#!/usr/bin/env bash
# Builds the data model into DIR: model.js, model_bg.wasm and the licences.
# usage: build-model.sh DIR      needs: rust with wasm32-unknown-unknown, wasm-bindgen of the version in model/Cargo.toml, python3
# With no DIR it builds the program the tests use instead, which needs only rust and python3.
set -euo pipefail
here=$(cd "$(dirname "$0")/.." && pwd); cd "$here/model"
commit=d57f5d50406fccf47dc839034feb0bed576d4d48
if [ "$(cat engine/.ready 2>/dev/null)" != "$commit $(cat prepare.py extra.rs | sha256sum)" ]; then
  rm -rf engine; git init -q engine; git -C engine fetch -q --depth 1 https://github.com/storytold/gridcraft "$commit"; git -C engine checkout -q FETCH_HEAD; rm -rf engine/.git
  python3 prepare.py engine; echo "$commit $(cat prepare.py extra.rs | sha256sum)" > engine/.ready
fi
if [ $# = 0 ]; then cargo build --locked --config 'profile.release.lto=false' --config 'profile.release.codegen-units=16' --config 'profile.release.opt-level=2' --release; exit; fi
cargo build --locked --release --lib --target wasm32-unknown-unknown
mkdir -p "$1"; wasm-bindgen --target web --no-typescript --out-name model --out-dir "$1" target/wasm32-unknown-unknown/release/deskwork_model.wasm
cp engine/LICENSE-MIT engine/LICENSE-APACHE engine/NOTICE "$1/"; ls -l "$1"
