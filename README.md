# Pagely

A lightweight word processor for Windows, in the style of Microsoft Word and Google Docs.
It is a Tauri 2 app using the system WebView2, so the program stays a few MB.
Sister app of [Sheetly](https://github.com/Zecay/sheetly).

**Status:** early alpha, not tested by hand yet.

## Features
- Page view with real page sizes (A4, Letter, Legal, A5, custom), margins, orientation, page breaks, header, footer and page numbers
- Fonts, sizes, bold/italic/underline/strike, sub/superscript, text color, highlight, clear formatting
- Paragraph styles (Normal, Title, Subtitle, Heading 1–4, Quote, Code), alignment, line and paragraph spacing, indents
- Bulleted and numbered lists (nested, several numbering styles), tables (grid picker, rows/columns, header row, cell shading), pictures (paste, drop, resize), links, symbols, date, horizontal line
- Find and replace (match case, whole words), navigation pane from headings, word count, zoom, spell check, light and dark interface
- Opens and saves Word **.docx**, native **.pagely**, **.txt**, **.md** and **.html**; PDF through the print dialog
- Undo/redo, autosave recovery after a crash, recent files

## Build
```
npm install
npm run build          # type check + frontend bundle
npm run tauri build    # release exe + NSIS installer (run from PowerShell)
npm test               # unit tests for the file formats and sanitizer
```
