#!/bin/bash
# Oʻzbek Alifbo {VERSION} - installer for Word for Mac (2016 or later).
# Copies UzAlifbo.dotm into Word's Startup folder, so the add-in loads every time Word starts.
# This file must keep Unix (LF) line endings.

cd "$(dirname "$0")" || exit 1
SRC="$PWD/UzAlifbo.dotm"

echo
echo "  Oʻzbek Alifbo {VERSION}  -  Lotin / Кирилл / Yangi alifbo, Word for Mac"
echo "  ======================================================================"
echo

if [ ! -f "$SRC" ]; then
  echo "  [!] UzAlifbo.dotm topilmadi. ZIP faylni ikki marta bosib oching va Install.command ni"
  echo "      ochilgan UzAlifbo papkasidan ishga tushiring."
  echo "  [!] UzAlifbo.dotm not found. Double-click the ZIP to extract it, then run"
  echo "      Install.command from the extracted UzAlifbo folder."
  echo
  exit 1
fi

# Word's Startup folder (Finder shows it as "User Content/Startup/Word")
OFFICE="$HOME/Library/Group Containers/UBF8T346G9.Office"
if [ ! -d "$OFFICE" ]; then
  echo "  [!] Microsoft Word topilmadi. Word'ni bir marta oching va yoping, so'ng qayta urinib ko'ring."
  echo "  [!] Microsoft Word was not found. Open and close Word once, then run this again."
  echo
  exit 1
fi
UC="$OFFICE/User Content.localized"
[ -d "$UC" ] || { [ -d "$OFFICE/User Content" ] && UC="$OFFICE/User Content"; }
SU="$UC/Startup.localized"
[ -d "$SU" ] || { [ -d "$UC/Startup" ] && SU="$UC/Startup"; }
DEST="$SU/Word"

if pgrep -xq "Microsoft Word"; then
  echo "  Microsoft Word ochiq. Ishingizni saqlang, Word'dan chiqing (Cmd+Q) va Enter ni bosing."
  echo "  Microsoft Word is open. Save your work, quit Word (Cmd+Q), then press Enter."
  read -r _
fi

mkdir -p "$DEST" && cp -f "$SRC" "$DEST/UzAlifbo.dotm"
if [ $? -ne 0 ]; then
  echo "  [!] Faylni nusxalab bo'lmadi / Could not copy the file:"
  echo "      $DEST"
  echo
  exit 1
fi
# a downloaded file is quarantined by macOS: clear that on the installed copy
xattr -d com.apple.quarantine "$DEST/UzAlifbo.dotm" 2>/dev/null

echo "  [OK] O'rnatildi / Installed:"
echo "       $DEST/UzAlifbo.dotm"
echo
echo "  Word'ni oching: lentada \"Oʻzbek Alifbo\" yorlig'i paydo bo'ladi."
echo "  Open Word: an \"Oʻzbek Alifbo\" tab appears on the ribbon."
echo
echo "  Bu oynani yopishingiz mumkin. / You can close this window."
echo
