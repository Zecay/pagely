# Pagely

A lightweight word processor for Windows, in the style of Microsoft Word and Google Docs.
It is a Tauri 2 app using the system WebView2, so the installer is about 1 MB and the program about 3 MB.
Sister app of [Sheetly](https://github.com/Zecay/sheetly).

**[Use Pagely in your browser](https://zecay.dev/pagely/)** (nothing to install) · **[Download for Windows](https://zecay.dev/download/pagely/)** · More projects: [zecay.dev](https://zecay.dev)

**Status:** alpha. Please report bugs in [Issues](../../issues).

![Pagely](docs/screenshots/01-home.png)

## Download
Get `Pagely_<version>_x64-setup.exe` from [Releases](../../releases). It installs for the current user (no admin needed) and adds Pagely to "Open with" for .docx, .pagely, .txt and .md files.
Windows 10/11 with WebView2 (already part of Windows 11).

## Features
- Page view with real page sizes (A4, Letter, Legal, A5, custom), margins, orientation, page breaks, header, footer and page numbers
- Fonts, sizes, bold/italic/underline/strike, sub/superscript, text color, highlight, Format Painter, Change Case, clear formatting
- Paragraph styles (Normal, Title, Subtitle, Heading 1–4, Quote, Code), alignment, line and paragraph spacing, indents
- Bulleted and numbered lists (nested, several numbering styles), tables (grid picker, rows/columns, header row, cell shading), pictures (paste, drop, resize), links, symbols, date, horizontal line, table of contents
- Autoformat while typing (`- `, `1. `, `# `, `> `, `--`)
- Find and replace (match case, whole words), navigation pane from headings, word count, zoom, spell check
- Themes with animated backgrounds, light and dark interface
- Opens and saves Word **.docx**, native **.pagely**, **.txt**, **.md** and **.html**; PDF through the print dialog; paste from Word and Google Docs
- Undo/redo, autosave recovery after a crash, recent files

## Screenshots
| | |
|---|---|
| ![Insert tab and tables](docs/screenshots/02-insert-table.png) | ![Navigation pane](docs/screenshots/03-pages-navigation.png) |
| ![Dark mode](docs/screenshots/04-dark-mode.png) | ![Themes panel](docs/screenshots/05-themes-panel.png) |
| ![Northern Lights theme](docs/screenshots/06-theme-northern-lights.png) | ![File menu](docs/screenshots/07-file-menu.png) |

## Build
Needs Node.js 20+, Rust and the Visual Studio C++ build tools.
```
npm install
npm run build          # type check + frontend bundle
npm test               # unit tests for the file formats and sanitizer
npm run tauri build    # release exe + NSIS installer (run from PowerShell)
```

## License
[MIT](LICENSE)
