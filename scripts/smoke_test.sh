#!/usr/bin/env bash
# smoke_test.sh — verify all endpoints after deploy.
# Usage:
#   ./smoke_test.sh                                     # uses production URL
#   ./smoke_test.sh http://localhost:8000               # local dev
set -euo pipefail

BASE_URL="${1:-https://pptx-generator-cmf4.onrender.com}"
SAMPLES="$(dirname "$0")/../samples"
OUT="${TMPDIR:-/tmp}"

echo "▶ Target: $BASE_URL"
echo ""

# 1. Health
printf "[1/5] GET /health      "
if curl -sf "$BASE_URL/health" -o /tmp/_health.json; then
    echo "✓ $(cat /tmp/_health.json | python3 -c 'import sys,json; d=json.load(sys.stdin); print(d["status"], "entities="+str(d["entities_registered"]))')"
else
    echo "✗"; exit 1
fi

# 2. Entities
printf "[2/5] GET /entities    "
if curl -sf "$BASE_URL/entities" -o /tmp/_entities.json; then
    echo "✓ $(python3 -c 'import json; print(", ".join(json.load(open("/tmp/_entities.json")).keys()))')"
else
    echo "✗"; exit 1
fi

# 3-5. /generate per entity
i=3
for entity in 5E ATH LPE; do
    payload="$SAMPLES/payload_$entity.json"
    out="$OUT/smoke_$entity.pptx"
    printf "[%d/5] POST /generate (%s)  " "$i" "$entity"
    if curl -sf -X POST "$BASE_URL/generate" \
            -H "Content-Type: application/json" \
            --data-binary "@$payload" \
            -o "$out"; then
        bytes=$(stat -c%s "$out" 2>/dev/null || stat -f%z "$out")
        echo "✓ $out ($bytes bytes)"
    else
        echo "✗"
    fi
    i=$((i + 1))
done

echo ""
echo "Done. Open the generated .pptx files from $OUT to inspect visually."
