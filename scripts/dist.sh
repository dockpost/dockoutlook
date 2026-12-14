#!/bin/sh
# Builds the component and lays it out in dist/ as Dockpost's add-on packer and
# DOCKPOST_LOCAL_ADDONS expect it: addon.toml and component.wasm.
set -eu
cd "$(dirname "$0")/.."
cargo build --locked --release --target wasm32-wasip2
rm -rf dist
mkdir dist
cp addon.toml dist/
cp target/wasm32-wasip2/release/dockpost_graph_provider.wasm dist/component.wasm
