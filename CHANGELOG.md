# Changelog

Each release on GitHub uses the section for its version as its "What's new" text.
Add a new `## x.y.z` section at the top before tagging a release.

## 1.1.0 — not released yet

- New: Word for Mac (2016 or later). `UzAlifbo-mac-1.1.0.zip` has the same add-in with a Mac installer (`Install.command`), an uninstaller and a guide in Uzbek and English.
- New: built-in self-test. In Word, run the macro `UzSelfTest` to check the add-in on your computer; it opens a report document.
- The Help window mentions Cmd+Z for Mac users.

## 1.0.1 — 2026-12-15

- Fixed: on Windows set to Russian, Uzbek and many other regional formats, every button failed with "Поле «Найти» содержит неверный шаблон поиска" / "The Find What text contains a Pattern Match expression which is not valid". Word search patterns no longer depend on the Windows list separator.
- Fixed: Word froze when converting a whole document that starts with a table (for example a two-column letterhead), from Latin to Cyrillic or to the new alphabet.
- Fixed: a word at the very end of a hyperlink's text stopped the conversion with an error. A word Word refuses to change is now left as it is and counted in the status bar instead.
- Search options left on in Word's Find dialog (ignore punctuation, match prefix and so on) no longer affect the conversion.

## 1.0.0 — 2026-12-15

First release.

- "Oʻzbek Alifbo" ribbon tab in Word with six conversions: Lotin ⇄ Кирилл, Lotin ⇄ Yangi alifbo (Ö Ğ Ş Ç), Кирилл ⇄ Yangi alifbo.
- Converts the selection, or the whole document (headers, footers, footnotes, comments and text boxes included) when nothing is selected.
- Keeps formatting, even inside a word. Each conversion is one Ctrl+Z step.
- Uzbek spelling rules: э at word start, е/ё/ю/я, ъ for the tutuq belgisi, сҳ (Isʼhoq), ц, soft-sign words such as сентябрь, and correct capitals (SH, Sh).
- Leaves links, e-mail addresses and Roman numerals unchanged.
- Option to write typographic oʻ gʻ ʼ in Latin output.
- Double-click installer (`Install.cmd`) and uninstaller.
