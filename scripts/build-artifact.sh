#!/usr/bin/env bash
# Build the Claude artifact version into dist-artifact/ (page + templates).
set -euo pipefail
cd "$(dirname "$0")/.."
npx vite build --config artifact/vite.config.ts
# Artifacts serve text, not .xlsx/.pptx: ship the templates as base64 text.
for f in qsc-template.pptx score-audit-template.xlsx qsc-report-template.xlsx; do
  base64 -i "public/$f" | tr -d '\n' > "dist-artifact/$f.b64.txt"
done
cp public/favicon.svg dist-artifact/favicon.svg
ls -la dist-artifact dist-artifact/assets
