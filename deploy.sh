#!/usr/bin/env bash
# Deploy manual dari Linux/macOS.
#   ./deploy.sh                       -> kirim kode + perbarui deployment
#   ./deploy.sh "keterangan versi"    -> dengan keterangan sendiri
#   DEPLOYMENT_ID=AKfycb... ./deploy.sh
#
# Syarat: npm install -g @google/clasp@2.4.2  lalu  clasp login
set -euo pipefail
cd "$(dirname "$0")"

KETERANGAN="${1:-Deploy manual $(date '+%Y-%m-%d %H:%M')}"

command -v clasp >/dev/null || { echo "clasp belum terpasang: npm install -g @google/clasp@2.4.2"; exit 1; }
[ -f "$HOME/.clasprc.json" ] || { echo "Belum login: clasp login"; exit 1; }
for berkas in src/Code.gs src/Index.html src/Database.gs; do
  [ -f "$berkas" ] || { echo "Berkas $berkas tidak ada."; exit 1; }
done

echo "Mengirim kode ke Apps Script..."
clasp push --force

if [ -n "${DEPLOYMENT_ID:-}" ]; then
  echo "Memperbarui deployment $DEPLOYMENT_ID (alamat aplikasi tetap)..."
  clasp deploy --deploymentId "$DEPLOYMENT_ID" --description "$KETERANGAN"
else
  echo "DEPLOYMENT_ID tidak diisi — membuat deployment BARU (alamat berubah)."
  read -r -p "Lanjutkan? [y/N] " jawab
  [ "$jawab" = "y" ] || { echo "Dibatalkan. Kode sudah terkirim, deployment belum diperbarui."; exit 0; }
  clasp deploy --description "$KETERANGAN"
fi
echo "Selesai."
