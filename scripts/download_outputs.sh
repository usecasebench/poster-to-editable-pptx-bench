#!/usr/bin/env bash
# Downloads the 4 original .pptx outputs published on usecasebench.com
# and runs deterministic OOXML forensics against data/checkpoints-35.json.
set -euo pipefail

BASE_URL="https://usecasebench.com/artifacts/poster-to-editable-pptx"
OUT_DIR="${1:-./downloaded-pptx}"
mkdir -p "$OUT_DIR"

FILES=(
  "gamma-5-output.pptx"
  "manus-2-lite-output.pptx"
  "notebooklm-output.pptx"
  "canva-cora-output.pptx"
)

for f in "${FILES[@]}"; do
  echo "Downloading $f ..."
  curl -fLsS "$BASE_URL/$f" -o "$OUT_DIR/$f"
  python3 scripts/inspect_pptx_forensics.py "$OUT_DIR/$f" data/checkpoints-35.json "$OUT_DIR/${f%.pptx}.forensics.json"
done

echo "Done. Forensics JSON files written to $OUT_DIR"
