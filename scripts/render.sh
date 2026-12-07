#!/usr/bin/env bash
# Pratinjau visual presentasi: .pptx -> PDF -> JPEG per slide.
#   bash scripts/render.sh presentasi.pptx [folder-keluaran] [dpi]
# Hasil: <folder>/presentasi.pdf dan <folder>/slide-1.jpg, slide-2.jpg, ... (dicetak di akhir).
# Butuh LibreOffice dan Poppler (bash scripts/setup.sh --full).
export PATH="$PATH:/opt/homebrew/bin:/usr/local/bin"
HERE="$(cd "$(dirname "$0")" && pwd)"
IN="$1"; OUT="${2:-$(dirname "$IN")/render}"; DPI="${3:-110}"
[ -f "$IN" ] || { echo "Pemakaian: bash render.sh presentasi.pptx [folder] [dpi]"; exit 1; }
command -v soffice  >/dev/null || { echo "LibreOffice belum ada: tampilan tidak bisa diperiksa (bash scripts/setup.sh --full)."; exit 2; }
command -v pdftoppm >/dev/null || { echo "Poppler belum ada: tampilan tidak bisa diperiksa (bash scripts/setup.sh --full)."; exit 2; }
mkdir -p "$OUT"
# Huruf Lato template (assets/fonts) dipakai pratinjau walau belum terpasang di komputer: LibreOffice headless membaca
# huruf lewat fontconfig, jadi folder huruf template ditambahkan ke konfigurasi sementara (konfigurasi sistem tetap dibaca).
FC="$(mktemp -d "${TMPDIR:-/tmp}/neuron-fc.XXXXXX")"
LO_FONTS=""
for d in /Applications/LibreOffice.app/Contents/Resources/fonts/truetype /usr/lib/libreoffice/share/fonts/truetype /opt/libreoffice*/share/fonts/truetype; do
  [ -d "$d" ] && LO_FONTS="$LO_FONTS<dir>$d</dir>"
done
cat > "$FC/fonts.conf" <<EOF
<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "fonts.dtd">
<fontconfig>
  <include ignore_missing="yes">/etc/fonts/fonts.conf</include>
  <dir>$HERE/../assets/fonts</dir>$LO_FONTS
  <cachedir>$FC/cache</cachedir>
</fontconfig>
EOF
export FONTCONFIG_FILE="$FC/fonts.conf"
trap 'rm -rf "$FC"' EXIT
PDF="$OUT/$(basename "${IN%.*}").pdf"
rm -f "$OUT"/slide-*.jpg "$PDF"          # jangan sampai memeriksa gambar/PDF dari render sebelumnya
python3 "$HERE/office/soffice.py" --headless --convert-to pdf --outdir "$OUT" "$IN" >/dev/null 2>&1 \
  || { echo "Konversi ke PDF gagal (LibreOffice)."; exit 3; }
[ -s "$PDF" ] || { echo "Konversi ke PDF gagal: $PDF tidak terbentuk."; exit 3; }
pdftoppm -jpeg -r "$DPI" "$PDF" "$OUT/slide" || { echo "PDF ke gambar gagal (pdftoppm)."; exit 3; }
echo "PDF: $PDF"; ls -1 "$OUT"/slide-*.jpg
