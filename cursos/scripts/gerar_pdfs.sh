#!/usr/bin/env bash
# Converte as apostilas e materiais (.md) em PDF. Requer pandoc e Chromium/Playwright (Node).
set -euo pipefail
cd "$(dirname "$0")/.."
CSS="$(pwd)/scripts/estilo_apostila.css"
OUT="$(pwd)/pdf"; mkdir -p "$OUT"
for md in excel/*.md excel/material-apoio/*.md powerbi/*.md powerbi/material-apoio/*.md vendas/*.md; do
  nome=$(basename "${md%.md}")
  toc=""; [[ "$nome" == Apostila_* ]] && toc="--toc --toc-depth=2"
  pandoc "$md" -s --embed-resources --css "$CSS" $toc --metadata toc-title="Sumário" -o "/tmp/$nome.html"
  node -e "
    const { chromium } = require('playwright');
    (async () => { const b = await chromium.launch(); const p = await b.newPage();
      await p.goto('file:///tmp/$nome.html'); await p.pdf({ path: '$OUT/$nome.pdf', format: 'A4', printBackground: true,
      displayHeaderFooter: true, headerTemplate: '<span></span>',
      footerTemplate: '<div style=\"font-size:8px;width:100%;text-align:center;color:#888\"><span class=pageNumber></span></div>',
      margin: { top: '18mm', bottom: '18mm', left: '14mm', right: '14mm' } }); await b.close(); })();"
  echo "PDF: pdf/$nome.pdf"
done
