#!/usr/bin/env sh
# Regenerate src/rust/vendor.tar.xz from src/rust/Cargo.lock.
#
# Run from the package root after any change to src/rust/Cargo.lock:
#
#   sh tools/vendor-crates.sh
#
# Requires network access, cargo, xz, and GNU tar. The tarball is written with
# sorted entries and fixed timestamps, owners, and modes, so an unchanged
# Cargo.lock produces an identical file.
set -eu

cd "$(dirname "$0")/../src/rust"

rm -rf vendor
cargo vendor --locked --quiet vendor > /dev/null

rm -f vendor.tar.xz
XZ_OPT=-9 tar \
  --sort=name \
  --mtime='2000-01-01 00:00:00Z' \
  --owner=0 --group=0 --numeric-owner \
  --mode="u+rwX,go+rX,go-w" \
  --no-xattrs \
  -cJf vendor.tar.xz vendor

rm -rf vendor

echo "Wrote src/rust/vendor.tar.xz ($(wc -c < vendor.tar.xz) bytes)"
