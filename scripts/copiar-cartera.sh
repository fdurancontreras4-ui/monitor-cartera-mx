#!/bin/bash
# Copia el Excel «Cuentas Postventa» (OneDrive, sincronizado en este Mac) al repo como cartera.xlsx
# y, si cambió, hace commit + push SOLO de cartera.xlsx. El Excel original solo se lee: nunca se escribe.
# Uso: scripts/copiar-cartera.sh [--dry-run]
set -euo pipefail
ORIGEN="$HOME/Library/CloudStorage/OneDrive-VictoriaS.A/PostVenta/Cuentas Postventa.xlsx"
REPO="$(cd "$(dirname "$0")/.." && pwd)"
DESTINO="$REPO/cartera.xlsx"
DRY=0; for a in "$@"; do [ "$a" = "--dry-run" ] && DRY=1; done

[ -f "$ORIGEN" ] || { echo "✗ No encuentro $ORIGEN (¿OneDrive sincronizado?)"; exit 1; }

# Si OneDrive no está corriendo, la copia local quedó congelada en la última vez que sincronizó.
# Subir eso es peor que no subir nada: el tablero se vería al día mostrando datos viejos.
# Con --sin-onedrive se salta esta comprobación (para subir a propósito lo que haya en disco).
if [ "${1:-}" != "--sin-onedrive" ] && ! pgrep -x OneDrive >/dev/null 2>&1; then
  echo "✗ OneDrive no está corriendo: «Cuentas Postventa» en este Mac puede estar viejo. No subo nada."
  echo "  Abre OneDrive (Aplicaciones → OneDrive), espera a que el ícono diga «Actualizado» y vuelve a correr esto."
  exit 2
fi
EDAD=$(( ( $(date +%s) - $(stat -f %m "$ORIGEN") ) / 86400 ))
[ "$EDAD" -ge 7 ] && echo "  ⚠ el Excel local no cambia hace $EDAD días; si en la nube sí lo editaste, OneDrive no está bajando los cambios."
TMP="$(mktemp -d)/cartera.xlsx"
cp "$ORIGEN" "$TMP"   # en OneDrive «solo en la nube» esto fuerza la descarga

# validar que sea el Excel correcto (xlsx con la hoja MARE MX) antes de pisar cartera.xlsx
python3 -I - "$TMP" <<'EOF'
import sys, zipfile, re
z = zipfile.ZipFile(sys.argv[1])
hojas = re.findall(r'<sheet [^>]*name="([^"]+)"', z.read("xl/workbook.xml").decode("utf-8"))
if not hojas or hojas[0] != "MARE MX":
    sys.exit(f"✗ El archivo no parece la cartera: primera hoja = {hojas[:1]}")
print(f"  ✓ Excel válido · {len(hojas)} hojas · primera: {hojas[0]}")
EOF

if cmp -s "$TMP" "$DESTINO"; then echo "  ✓ cartera.xlsx ya está al día (sin cambios)"; exit 0; fi
MOD="$(stat -f '%Sm' -t '%Y-%m-%d %H:%M' "$ORIGEN")"
if [ $DRY = 1 ]; then echo "  (dry-run) cartera.xlsx cambiaría (Excel guardado $MOD)"; exit 0; fi
cp "$TMP" "$DESTINO"
cd "$REPO"
git add cartera.xlsx
git commit -q -m "cartera: actualiza desde Cuentas Postventa (guardado $MOD)" -- cartera.xlsx
# estado.json (qué hora tiene cada dato en el tablero) se arma desde git, así que va después del commit
# y se funde en él para que se publiquen juntos
python3 -I "$REPO/scripts/estado-datos.py" | sed 's/^/  /'
git add estado.json
git commit -q --amend --no-edit
git push -q origin main
echo "  ✓ cartera.xlsx actualizado y publicado (Excel guardado $MOD) · $(git log --oneline -1)"
