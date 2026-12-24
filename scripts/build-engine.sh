#!/bin/sh
# Builds engine/ for the browser into src/engine/duke_sheets.wasm.
# Needs Rust with the wasm32-unknown-unknown target, wasm-bindgen 0.2.108 (the version in Cargo.lock) and wasm-opt.
set -eu
cd "$(dirname "$0")/.."
root=$PWD
out=$(mktemp -d "${TMPDIR:-/tmp}/engine.XXXXXX")
trap 'rm -rf "$out"' EXIT

# Panic messages name source files; leave out where they are on this computer.
paths="'--remap-path-prefix=$root=.', '--remap-path-prefix=${CARGO_HOME:-$HOME/.cargo}=cargo', '--remap-path-prefix=$(rustc --print sysroot)=rust'"
(cd engine/bindings/wasm && CARGO_TARGET_DIR="$out/target" cargo build --release --locked --target wasm32-unknown-unknown \
  --config "target.wasm32-unknown-unknown.rustflags=[$paths]")
wasm-bindgen --target web --out-dir "$out" "$out/target/wasm32-unknown-unknown/release/duke_sheets_wasm.wasm"
wasm-opt -O3 --enable-reference-types --enable-bulk-memory --enable-nontrapping-float-to-int --enable-sign-ext \
  --enable-mutable-globals --enable-multivalue "$out/duke_sheets_wasm_bg.wasm" -o "$root/src/engine/duke_sheets.wasm"
