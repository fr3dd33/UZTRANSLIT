# Oʻzbek Alifbo — Uzbek alphabet converter for Microsoft Word

A Word add-in that converts Uzbek text between three scripts, in every direction:

| Lotin (official Latin) | Кирилл (Cyrillic) | Yangi alifbo (Turkish-style) |
|---|---|---|
| Oʻ oʻ | Ў ў | Ö ö |
| Gʻ gʻ | Ғ ғ | Ğ ğ |
| Sh sh | Ш ш | Ş ş |
| Ch ch | Ч ч | Ç ç |

`Oʻzbekiston → Ўзбекистон → Özbekiston` · `shahar → шаҳар → şahar` · `choʻqqi → чўққи → çöqqi`

![Ribbon](assets/ribbon-screenshot.png)

## ⬇️ Yuklab olish / Download

**[Eng soʻnggi versiyani yuklab olish / Download the latest version](../../releases/latest)**

1. Download **`UzAlifbo-x.y.z.zip`** from the release's **Assets** list.
2. Right-click the ZIP → **Extract All** (Извлечь все).
3. Close Word and double-click **`Install.cmd`**. If Windows warns you, click **More info → Run anyway**.
4. Open Word: an **Oʻzbek Alifbo** tab appears on the ribbon.

`Uninstall.cmd` removes it. Requires Windows with Word 2016, 2019, 2021 or Microsoft 365.

1. **`UzAlifbo-x.y.z.zip`** faylini yuklab oling (**Assets** boʻlimida).
2. ZIP ustida oʻng tugma → **Extract All / Извлечь все**.
3. Word'ni yoping va **`Install.cmd`** ni ikki marta bosing. Windows ogohlantirsa: **Подробнее / More info → Выполнить в любом случае / Run anyway**.
4. Word'ni oching: lentada **Oʻzbek Alifbo** yorligʻi paydo boʻladi.

### Mac

Word 2016 for Mac or later (2019, 2021, Microsoft 365).

1. Download **`UzAlifbo-mac-x.y.z.zip`** and double-click it to extract.
2. Quit Word (Cmd+Q).
3. Right-click **`Install.command`** → **Open** → **Open**. If macOS offers no Open button, go to **System Settings → Privacy & Security → Open Anyway**.
4. Open Word: the **Oʻzbek Alifbo** tab appears.

`README.txt` in the ZIP has the Uzbek steps, a Terminal alternative and a manual install. `Uninstall.command` removes the add-in.

## Use

1. Select text, or select nothing to convert the whole document.
2. Click a button: **Lotin → Кирилл**, **Кирилл → Lotin**, **Lotin → Yangi**, **Yangi → Lotin**, **Кирилл → Yangi** or **Yangi → Кирилл**.
3. Ctrl+Z (Cmd+Z on a Mac) undoes the whole conversion in one step.

What it does:

- Keeps formatting, even when part of a word is bold or coloured.
- Converts the body, headers, footers, footnotes, comments and text boxes.
- Leaves URLs, e-mail addresses (`www.kun.uz`, `info@gov.uz`) and Roman numerals (`XXI asr`) unchanged.
- Applies the Uzbek spelling rules:
  - `e` → `э` at the start of a word or after a vowel: `ertak → эртак`, `poeziya → поэзия`.
  - `ye/yo/yu/ya` → `е/ё/ю/я`, but `yoʻl → йўл`.
  - Tutuq belgisi `ʼ` ↔ `ъ`: `maʼno ↔ маъно`.
  - `sʼh` ↔ `сҳ` (`Isʼhoq ↔ Исҳоқ`; in the new alphabet it is simply `Ishoq`).
  - `ц` → `s` or `ts` (`цирк → sirk`, `милиция → militsiya`), and back for `-tsiya`/`-tsion`.
  - Common soft-sign words: `sentyabr → сентябрь`, `kompyuter → компьютер`.
- Writes capitals correctly: `SH`/`Sh` ↔ `Ш` ↔ `Ş`, `ЎЗБЕКИСТОН → OʻZBEKISTON`.
- Accepts any apostrophe in Latin input: `' ʻ ʼ ‘ ’` and the backtick.

Options on the ribbon:

- **Tipografik apostrof**: write `oʻ gʻ` (U+02BB) and `ʼ` (U+02BC) in Latin output instead of a plain `'`.
- **Havola va e-mailga tegmaslik**: skip links and e-mail addresses (on by default).

The macros `UzLatinToCyrillic`, `UzCyrillicToLatin`, `UzLatinToNew`, `UzNewToLatin`, `UzCyrillicToNew` and `UzNewToCyrillic` can be put on the Quick Access Toolbar or given keyboard shortcuts (File → Options → Customize Ribbon → Keyboard shortcuts → Macros). Other VBA code can call `UzTransliterate("matn", 1)`. Modes are 1 = Lat→Cyr, 2 = Cyr→Lat, 3 = Lat→New, 4 = New→Lat, 5 = Cyr→New, 6 = New→Cyr.

Known limits: some Russian loanwords need a dictionary to come out exactly right in Cyrillic (`funksiya → функсия`, where the standard spelling is `функция`), so check those by hand.

## Build from source

Needs Node.js 22 or later.

```powershell
node build.js
```

To install your own build into Word, run `install.ps1` (and `uninstall.ps1` to remove it).

`node build.js --release` also writes `dist/UzAlifbo-<version>.zip`, `dist/UzAlifbo-mac-<version>.zip` and `dist/release-notes.md`. The Windows ZIP holds `UzAlifbo.dotm`, `Install.cmd`, `Uninstall.cmd` and `README.txt` (from `release/`); the Mac ZIP holds the same add-in with `Install.command`, `Uninstall.command` and `README.txt` (from `release/mac/`). Both use the same `UzAlifbo.dotm`.

- `src/UzAlifbo.bas`: the VBA converter (ASCII only; non-ASCII characters are written as `ChrW`/`\uXXXX`). It runs on Windows and Mac; `#If Mac` picks the message box.
- `src/UzAlifboTest.bas`: the built-in self-test `UzSelfTest`. `build.js` adds the word lists from `tests/cases.json`.
- `src/customUI.xml`: the ribbon tab. `assets/*.png` are the icons; `tools/make-icons.ps1` redraws them.
- `build.js`: packs everything into `dist/UzAlifbo.dotm` with Node.js only. It writes the VBA project (`vbaProject.bin`, [MS-OVBA] in an [MS-CFB] compound file) from source, so Word is not needed to build.

Tests run against real Word, in a separate hidden instance. Open documents are not touched.

```powershell
powershell -ExecutionPolicy Bypass -File tests\run-tests.ps1
```

```powershell
powershell -ExecutionPolicy Bypass -File tests\ui-check.ps1
```

`run-tests.ps1` covers all six directions, typographic apostrophes, round trips, formatting inside a word, headers, link skipping, single-step undo, selection-only conversion and a letter that starts with a table, and runs the built-in self-test. `ui-check.ps1` opens a visible Word window and clicks a ribbon button through UI Automation.

On a Mac there is no automated runner: open Word, then **Tools → Macro → Macros… → UzSelfTest → Run**. It runs the same word lists and document checks inside Word and opens a report document.

## Publishing a release

GitHub Actions builds and publishes releases. Word isn't needed on GitHub's side, but run the tests above locally first.

1. Set `"version"` in `package.json`, for example `1.1.0`.
2. Add a `## 1.1.0 — date` section at the top of `CHANGELOG.md`. It becomes the release's "What's new" text.
3. Commit and push, then tag:

```powershell
git tag v1.1.0
```

```powershell
git push origin v1.1.0
```

The **Release** workflow checks that the tag matches `package.json`, builds the add-in and creates the GitHub release with `UzAlifbo-1.1.0.zip` and `UzAlifbo.dotm` attached. The **Build** workflow runs on every push, and its package can be downloaded from the run's Artifacts to try before tagging.
