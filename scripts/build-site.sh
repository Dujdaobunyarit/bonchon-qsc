#!/usr/bin/env bash
# Build the GitHub Pages version into dist-site/ (data and templates come from Supabase).
set -euo pipefail
cd "$(dirname "$0")/.."
npx vite build --config site/vite.config.ts
cp public/favicon.svg dist-site/favicon.svg
touch dist-site/.nojekyll
ls -la dist-site dist-site/assets
