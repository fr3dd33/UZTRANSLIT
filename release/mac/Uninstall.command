#!/bin/bash
# Oʻzbek Alifbo {VERSION} - removes the add-in from Word for Mac's Startup folder.
# This file must keep Unix (LF) line endings.

echo
echo "  Oʻzbek Alifbo - o'chirish / uninstall"
echo

if pgrep -xq "Microsoft Word"; then
  echo "  Microsoft Word ochiq. Word'dan chiqing (Cmd+Q) va Enter ni bosing."
  echo "  Microsoft Word is open. Quit Word (Cmd+Q), then press Enter."
  read -r _
fi

OFFICE="$HOME/Library/Group Containers/UBF8T346G9.Office"
found=0
for d in "$OFFICE/User Content.localized/Startup.localized/Word" "$OFFICE/User Content/Startup/Word" \
         "$OFFICE/User Content.localized/Startup/Word" "$OFFICE/User Content/Startup.localized/Word"; do
  if [ -f "$d/UzAlifbo.dotm" ]; then
    rm -f "$d/UzAlifbo.dotm" && echo "  [OK] O'chirildi / Removed: $d/UzAlifbo.dotm" && found=1
  fi
done
[ $found -eq 1 ] || echo "  O'rnatilmagan / Not installed."
echo
