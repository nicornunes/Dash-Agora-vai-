#!/usr/bin/env bash
# Gera a planilha, recalcula as fórmulas no LibreOffice e marca o workbook
# para recalcular na abertura. Uso: ./scripts/build.sh
set -euo pipefail

RAIZ="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
SAIDA="$RAIZ/Controle-de-Contas.xlsx"

python3 -c 'import openpyxl' 2>/dev/null || pip install --quiet openpyxl

if [ ! -f /usr/lib/libreoffice/share/registry/calc.xcd ]; then
  echo "LibreOffice Calc ausente (o pacote libreoffice-core sozinho nao abre arquivo nenhum)."
  echo "Instale com: apt-get update && apt-get install -y --no-install-recommends libreoffice-calc"
  exit 1
fi

RECALC="$(find "$HOME/.claude/skills" -path '*/xlsx/scripts/recalc.py' 2>/dev/null | head -1)"
if [ -z "$RECALC" ]; then
  echo "recalc.py da skill xlsx nao encontrado; a planilha sera gerada sem valores em cache."
fi

python3 "$RAIZ/scripts/gerar_planilha.py" "$SAIDA"

if [ -n "$RECALC" ]; then
  python3 "$RECALC" "$SAIDA" 120
fi

python3 "$RAIZ/scripts/forcar_recalculo.py" "$SAIDA"
echo "pronto: $SAIDA"
