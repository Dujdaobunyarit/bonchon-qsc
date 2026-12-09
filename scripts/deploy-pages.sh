#!/usr/bin/env bash
# Build the site and publish dist-site/ to the gh-pages branch (GitHub Pages).
set -euo pipefail
cd "$(dirname "$0")/.."
bash scripts/build-site.sh
rev=$(git rev-parse --short HEAD)
tmp=$(mktemp -d)
cp -R dist-site/. "$tmp/"
git -C "$tmp" init -q -b gh-pages
git -C "$tmp" add -A
git -C "$tmp" -c user.name="$(git config user.name)" -c user.email="$(git config user.email)" \
  commit -q -m "Deploy site from $rev"
git -C "$tmp" push -q -f "$(git remote get-url origin)" gh-pages
rm -rf "$tmp"
echo "Published gh-pages from $rev"
