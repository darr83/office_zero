# Development status

This file is the honest record of what Office Zero can and cannot do today.
It is updated in the same change as the code it describes.

Last updated: 29 November 2026. Version 0.1.0 with Phase 2 unreleased. Phases complete: 0, 1 and 2 of 7.

**Writer edits Word documents. Sheets and Slides cannot edit yet.** Writer
compatibility has been checked against files made by LibreOffice and
python-docx only. **No file made by Microsoft Word has been tested yet**, so
no claim is made about Word files.

## What works today

| Area                                                                                                             | Status                                                                                                                      |
| ---------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------- |
| Home screen: new blank document, spreadsheet, presentation                                                       | Works                                                                                                                       |
| Recent files, pinning, removing, search, "file not found" marking                                                | Works                                                                                                                       |
| Opening .xlsx and .pptx (and macro and template variants)                                                        | Opens and validates the file and shows a summary of it. Content is not displayed or editable yet                            |
| Save and Save as for spreadsheets and presentations                                                              | Works. A new blank file is written as a valid Office file. An opened file is copied byte for byte, so nothing in it is lost |
| Native open and save dialogs, drag and drop, opening from Explorer or the command line                           | Works (checked on Linux; built for Windows by CI)                                                                           |
| One window with Home, Writer, Sheets and Slides; "Move to new window"                                            | Works                                                                                                                       |
| Light and dark themes, "Match Windows"                                                                           | Works                                                                                                                       |
| Writer: open, edit and save .docx                                                                                | Works. See "Writer" below                                                                                                   |
| Sheets shell: grid of 1,048,576 rows by 16,384 columns, cell selection by mouse and keyboard, "Go to cell", zoom | Works (cells cannot hold values yet)                                                                                        |
| Slides shell: blank 16:9 slide, slide list, zoom                                                                 | Works (no editing yet)                                                                                                      |
| Crash recovery of the shell's own state (which documents were open)                                              | Works                                                                                                                       |
| Settings: theme, how often recovery information is saved, crash report choice                                    | Works. Crash reporting itself is not built, and the choice is off by default                                                |
| Windows installer (NSIS) with Start menu and desktop shortcuts                                                   | Built by CI, unsigned. See "Not yet verified"                                                                               |
| File associations                                                                                                | Offered as checkboxes in the installer, all unticked by default                                                             |

## Writer

Writer opens .docx (and .docm, .dotx, .dotm) files and shows them as pages in
print layout. What it does:

- **Text formatting**: bold, italic, underline, strikethrough, superscript and
  subscript, font, size, colour, highlight, clear formatting. Character and
  paragraph styles from the file are shown as Word defines them.
- **Paragraphs**: alignment, line spacing, space before and after, indents,
  the Styles gallery (a heading followed by Enter moves on to the next style).
- **Lists**: bulleted and numbered lists, nested levels with Tab and
  Shift+Tab, numbering in Word's formats (1, a, i, A, I, 01, 1st).
- **Tables**: insert, add and delete rows and columns, merge and split cells,
  drag column edges to resize. Borders, shading and merged cells in a file are
  shown.
- **Pictures**: insert from a file, paste or drop, resize by dragging the
  corner. PNG, JPEG and GIF.
- **Links**, **page breaks**, **line breaks** and **tabs**.
- **Page layout**: margins, portrait or landscape, paper size (A3, A4, A5,
  Letter, Legal). Documents with several sections keep each section's own
  page size and orientation.
- **Pagination** follows Word's rules for keeping lines and paragraphs
  together, widows and orphans, page breaks before, and section breaks
  starting on the next, odd or even page.
- **Headers and footers** from the file are shown on every page, with page
  numbers (PAGE and NUMPAGES fields) filled in. First page and even page
  headers are respected.
- **Find and replace** (Ctrl+F, Ctrl+H), with match case and whole words.
- **Status bar**: "Page X of Y" and a word count.
- **Export as PDF** (desktop app only) with the fonts embedded, drawn from the
  same layout as the screen, links included. **Print** through the Windows
  print dialog.
- **Save, Save as, and a prompt before closing** a document or the window with
  unsaved changes.

### How saving keeps a file intact

Saving rewrites only what changed. Every part of the package the editor does
not touch (comments, custom XML, themes, settings, unknown parts) is written
back byte for byte. Inside the main document, every top-level paragraph or
table the user did not edit is copied from the original file byte for byte.
Edited paragraphs are rewritten, and anything inside them that the editor does
not understand (fields, bookmarks, tracked changes, content controls, drawing
objects) is carried through as it was.

This is the Phase 2 gate, and it is tested: every .docx in the corpus is read,
saved untouched (the document part must not change at all), and saved with
every paragraph rewritten (the result must read back to the same model, open
in python-docx, and give the same text in LibreOffice).

### Writer limits today

- Headers, footers, footnotes, endnotes and comments are **shown but cannot be
  edited**. Footnotes and comments are kept on save but not shown.
- Floating pictures and text boxes are shown in line with the text, not where
  they float. They are saved unchanged.
- Tracked changes are kept on save. Inserted text shows as plain text, deleted
  text is hidden, and changes cannot be accepted or rejected. Equations and
  content controls show their text and cannot be edited.
- No custom tab stops (tabs use the default spacing), columns, borders around
  paragraphs, or editing of styles.
- Fields other than page numbers show their last stored result.
- Fonts that are not installed are replaced by a matching free font (Calibri by
  Carlito, Cambria by Caladea, Arial, Times New Roman and Courier New by
  Liberation). Line breaks can then fall in different places than in Word.
- Recovery after a crash restores which files were open, **not unsaved edits**.
- Export as PDF is not offered in the browser preview, only in the desktop app.
- Legacy .doc files still need the converter add-on, which is not built yet.

## The rule: nothing on screen does nothing

Every button, menu item and link that is visible does something real. Features
that are not built are left out of the interface, not shown greyed out. The
ribbon is built from data, and a tab or group with no working commands is not
drawn. An automated browser test checks that every ribbon button is enabled.

Because of that rule, these items from the approved mockups are **not shown yet**:

- Ribbon tabs for Review, References, Formulas, Data and so on. Writer has
  Home, Insert, Layout, View and a Table tab that appears inside a table.
  Sheets and Slides have Home and View.
- Templates on the home screen. A template needs an editor to be useful.
- "Browse folders" and cloud locations in the home screen sidebar. "Open" uses
  the normal Windows file dialog.
- The formula bar input in Sheets and the notes pane in Slides.
- Language in the status bar. Writer shows the page and word count.

## Not built yet

- Editing spreadsheets (Phase 3) and presentations (Phase 4), and displaying
  their content.
- PDF export and printing for Sheets and Slides.
- Legacy .doc, .xls and .ppt files. The app recognises them and explains that
  they need the optional converter add-on, which is not built yet.
- Password-protected files. The app recognises them and says it cannot open them.
- Automatic updates.
- Crash reporting (the opt-in setting exists, nothing is ever sent).
- Microsoft Store package.
- Linux and macOS builds. The code compiles and runs on Linux for development.

## Not yet verified

These need a person, or equipment the build machines do not have:

- The app and installer have **not been run by hand on Windows 10 or 11**. CI
  builds them on Windows, starts the app and runs a silent install and
  uninstall, but nobody has clicked through the installer or the app there.
- The installer's file-association page is custom NSIS script and has not been
  seen on screen.
- Blank files made by Office Zero open in LibreOffice 24.2 and load in
  python-docx, openpyxl and python-pptx. They have **not been opened in
  Microsoft Word, Excel or PowerPoint**.
- Writer has **not been tested with documents made by Microsoft Word**. Saved
  files open in python-docx and LibreOffice 24.2 with the same text; they have
  not been opened in Word.
- Writer in the desktop app (PDF export, printing, native picture dialog) was
  built and its Rust side tested, but has not been clicked through by hand on
  Windows. The editor itself is tested in Chromium; Windows uses WebView2,
  which is also Chromium.
- PDF output is checked by tests for text, positions and fonts. It has not been
  compared by eye with Word's PDF of the same document.
- The installer is **unsigned**, so Windows SmartScreen will warn about it.
  See [DISTRIBUTION.md](DISTRIBUTION.md).
- Screen reader behaviour. The interface uses proper roles and labels and the
  colours meet contrast targets in tests, but it has not been tested with
  Narrator or NVDA. The Sheets grid is drawn on a canvas and announces only the
  selected cell.

## Known limits

- A theme change in one window reaches other open windows only when they restart.
- Crash recovery restores which files were open, not unsaved content.
- Files with more than 20,000 parts, a part over 512 MB, or over 1 GB unpacked are refused as a safety limit.
- The test corpus has files made by Office Zero, LibreOffice and Python
  libraries. It has **no files made by Microsoft Office** yet, because those
  need a licensed copy to produce.
- THIRD_PARTY_NOTICES.txt lists Rust crates for every platform, not only the
  ones in the Windows build, so it is longer than it needs to be.

## Differences from the plan

- Turborepo is not used. pnpm workspaces and Cargo workspaces are enough at this
  size, and one less tool is one less thing to break.
- The core is compiled natively only. The WebAssembly build is planned for when
  the web version starts.
- Templates and folder browsing are deferred (see above).

## How this was tested

- Rust: unit tests for the package reader, blank files, safe saving and
  storage, plus a corpus test that reads and rewrites every sample file and
  checks no part changed. Writer adds tests that every corpus .docx survives an
  untouched save and a full rewrite, and PDF tests that check where text lands.
- Writer: tests that the corpus samples come into the editor and back without
  change, that only edited paragraphs are sent for rewriting, and for the
  formatting, list, table, page setup and find commands. Browser tests open the
  corpus samples and check pages, headers, footers, page numbers, typing,
  tables and find and replace.
- Interface: unit and component tests (Vitest) and browser tests (Playwright).
- The desktop app was run on Linux, opening a file from the command line.
- CI runs all of the above, a licence scan, and the Windows build and smoke tests.
