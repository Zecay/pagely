# Changelog

## 0.3.0-alpha (2027-01-01)
- Bug hunter for developers: `npm run fuzz` lets many random testers use Pagely at once in a hidden browser and shortens each bug it finds to a few steps.
- Fixed: in Word files, text after a nested list could be lost, lists in table cells became plain text, a code block split into one block per line, and strikethrough made with the button was missing.
- Fixed: in Word files, alignment, line spacing and paragraph spacing of list items, line spacing in table cells, and table header rows were lost when opened again.
- Fixed: the View tab made the ribbon taller than the other tabs, so the page jumped; zoom buttons are centered; the File menu scrolls on short screens, and its first page is now called Home.
- Fixed: Escape did not close the font and size lists when they were opened with the arrow.
- Fixed: documents could change after saving and opening again, or after Undo and Redo (blank lines disappeared, paragraphs ended up inside lists or table cells).
- Fixed: Undo needed several steps to take back the Format Painter, and did not fully take back Sort.
- Fixed: adding or deleting rows and columns broke tables with merged cells; uneven tables are completed with empty cells.
- Fixed: in long documents text slowly slid down and could end up in the bottom margin or between pages.
- Fixed: with a top page margin of 0, a heading at the start pushed all text down against the drawn pages.
- Fixed: pasting lists or tables into a list or a table cell glued their lines together.
- Fixed: some damaged Word files showed an unclear error instead of opening.
- Saving over a Word document now warns when it has content Pagely cannot keep (tracked changes, comments, footnotes, text boxes, equations, sections and more), lists what would go, and offers Save a Copy.
- Fixed: text moved with Track Changes in Word disappeared when the document was opened.
- Fixed: text alignment inside table cells was lost when opening a Word document.
- More export formats (File > Export): Word Template (.dotx), OpenDocument Text (.odt), Rich Text Format (.rtf), Word XML Document (.xml) and Single File Web Page (.mht).
- Opens Word templates (.dotx), macro files (.docm, .dotm, macros are not kept) and Word XML Documents (.xml) as new documents.
- New Review tab: Spelling, Word Count and Read Aloud (Ctrl+Alt+Space, Esc stops), plus AutoCorrect switches.
- AutoCorrect: straight quotes become curly quotes, and web addresses become links as you type (both can be turned off in Review or File > Options).
- Sort (Home > Paragraph): selected paragraphs, list items, or table rows by the cursor's column, A to Z or Z to A, numbers in natural order.
- Show/Hide formatting marks (¶) in Home > Paragraph and View.
- Status bar shows "12 of 340 words" for a selection; Word Count counts the selection when there is one.
- Ctrl+G goes to a page; Shift+F3 cycles lowercase, UPPERCASE and Capitalize Each Word; Delete removes a selected picture.
- Fixed: the word count joined the last word of a paragraph with the first word of the next one (two paragraphs "Hello" and "World" counted as 1 word).
- Fixed: Undo did not undo page changes (margins, orientation, size, header and footer).
- Fixed: pasting a picture copied from a web page inserted nothing.
- Fixed: text dragged in from another app skipped the paste cleaner.
- Phone browsers: the page fits the screen width, the title stays visible, and the File menu and Appearance panel fit narrow screens.

## 0.2.0-alpha (2026-12-01)
- Appearance side panel with themes and wallpapers (shared with Sheetly), light and dark interface.
- File menu like Sheetly: Info, New, Open, Save, Save As, Export, Print and Options.
- Format Painter, Change Case and an automatic Table of Contents (headings with page numbers).
- Paste from Word and Google Docs keeps fonts, colours, lists and tables; better docx compatibility.
- Autoformat while typing: `- ` and `1. ` start lists, `# ` makes a heading, `> ` a quote, `--` a dash.
- Font and size boxes keep the selection; changing the font keeps the size; subscript and superscript are exclusive.
- Print hides the theme and adds no date or URL to the page.
- Dialogs close on a click outside.
- Fixed: horizontal lines and blank pages were lost when a saved .docx was opened again.
- Fixed: text in nested tables of Word files was dropped on open.
- Fixed: .txt and .md export left out lists inside table cells.

## 0.1.0-alpha
- First version: page-view editor, ribbon (Home, Insert, Layout, View), docx/pagely/txt/md/html open and save, print and PDF, find and replace, navigation pane, autosave recovery.
