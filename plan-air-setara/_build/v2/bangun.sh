#!/bin/bash
# Bangun deck v2: isi, gabung dengan slide 1 sampai 8, lalu PDF.
cd "$(dirname "$0")/../../.." || exit 1
T=$(mktemp -d); V=plan-air-setara/_build/v2; OUT="plan-air-setara/proposal/v2 Proposal Teknis SBCC AIR SETARA - Sanggabiz.pptx"
python3 $V/build_deck.py $T/isi.pptx && python3 tools/gabung_proposal.py $T/isi.pptx "$OUT" --lewati 0 --sampul $V/sampul.json && soffice --headless --convert-to pdf --outdir plan-air-setara/proposal "$OUT" >/dev/null 2>&1
