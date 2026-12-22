#!/bin/sh
# Everything a change must pass that needs no Office. CI runs this, and so
# does whoever is about to push.
#
#   scripts/gate.sh
#
# The code is linted for each platform it has a backend for and for Linux,
# where CI runs, because what one compiles another leaves out. The others are
# checked and never linked, so no linker of theirs is needed, only
# `rustup target add` of the three below. Their tests run only on their own
# platform.

set -eu
cd "$(dirname "$0")/.."

# The floor `Cargo.toml` declares, read from there so it is written once. The
# tools that depend on this build it on their own floors, so this one must not
# creep above theirs unnoticed.
floor=$(sed -n 's/^rust-version = "\(.*\)"$/\1/p' Cargo.toml)
[ -n "$floor" ] || { echo "Cargo.toml declares no rust-version" >&2; exit 1; }
rustup run "$floor" cargo --version >/dev/null 2>&1 ||
	rustup toolchain install "$floor" --profile minimal --no-self-update

set -x
cargo fmt --check
for platform in aarch64-apple-darwin x86_64-pc-windows-msvc x86_64-unknown-linux-gnu; do
	cargo clippy --locked --all-targets --target "$platform" -- -D warnings
done
RUSTDOCFLAGS="-D warnings" cargo doc --locked --lib --no-deps --document-private-items
cargo test --locked
cargo "+$floor" check --locked --all-targets
