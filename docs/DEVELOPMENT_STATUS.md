# Development status

This file is the honest record of what Office Zero can and cannot do today.
It is updated in the same change as the code it describes.

Last updated: 29 November 2026. Version 0.1.0. Phases complete: 0 and 1 of 7.

**Office Zero cannot edit documents yet.** This release is the foundation: the
app, its home screen, the three app shells and safe file handling. Writer comes
next (Phase 2).

## What works today

| Area                                                                                                             | Status                                                                                                                      |
| ---------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------- |
| Home screen: new blank document, spreadsheet, presentation                                                       | Works                                                                                                                       |
| Recent files, pinning, removing, search, "file not found" marking                                                | Works                                                                                                                       |
| Opening .docx, .xlsx, .pptx (and macro and template variants)                                                    | Opens and validates the file and shows a summary of it. Content is not displayed or editable yet                            |
| Save and Save as                                                                                                 | Works. A new blank file is written as a valid Office file. An opened file is copied byte for byte, so nothing in it is lost |
| Native open and save dialogs, drag and drop, opening from Explorer or the command line                           | Works (checked on Linux; built for Windows by CI)                                                                           |
| One window with Home, Writer, Sheets and Slides; "Move to new window"                                            | Works                                                                                                                       |
| Light and dark themes, "Match Windows"                                                                           | Works                                                                                                                       |
| Writer shell: blank A4 page, zoom, ribbon, status bar                                                            | Works (no typing yet)                                                                                                       |
| Sheets shell: grid of 1,048,576 rows by 16,384 columns, cell selection by mouse and keyboard, "Go to cell", zoom | Works (cells cannot hold values yet)                                                                                        |
| Slides shell: blank 16:9 slide, slide list, zoom                                                                 | Works (no editing yet)                                                                                                      |
| Crash recovery of the shell's own state (which documents were open)                                              | Works                                                                                                                       |
| Settings: theme, how often recovery information is saved, crash report choice                                    | Works. Crash reporting itself is not built, and the choice is off by default                                                |
| Windows installer (NSIS) with Start menu and desktop shortcuts                                                   | Built by CI, unsigned. See "Not yet verified"                                                                               |
| File associations                                                                                                | Offered as checkboxes in the installer, all unticked by default                                                             |

## The rule: nothing on screen does nothing

Every button, menu item and link that is visible does something real. Features
that are not built are left out of the interface, not shown greyed out. The
ribbon is built from data, and a tab or group with no working commands is not
drawn. An automated browser test checks that every ribbon button is enabled.

Because of that rule, these items from the approved mockups are **not shown yet**:

- Ribbon tabs for Insert, Layout, Formulas, Data, Review and so on. Today the
  ribbon has Home (file commands) and View (zoom and theme).
- Templates on the home screen. A template needs an editor to be useful.
- "Browse folders" and cloud locations in the home screen sidebar. "Open" uses
  the normal Windows file dialog.
- The formula bar input in Sheets and the notes pane in Slides.
- Word count, language and page-count details in the status bar.

## Not built yet

- Editing of any kind (Phase 2 Writer, Phase 3 Sheets, Phase 4 Slides).
- Displaying the content of an opened file.
- PDF export and printing.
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
- The installer is **unsigned**, so Windows SmartScreen will warn about it.
  See [DISTRIBUTION.md](DISTRIBUTION.md).
- Screen reader behaviour. The interface uses proper roles and labels and the
  colours meet contrast targets in tests, but it has not been tested with
  Narrator or NVDA. The Sheets grid is drawn on a canvas and announces only the
  selected cell.

## Known limits

- A theme change in one window reaches other open windows only when they restart.
- Crash recovery restores which files were open, not unsaved content (there is
  no content to lose yet).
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
  checks no part changed.
- Interface: unit and component tests (Vitest) and browser tests (Playwright).
- The desktop app was run on Linux, opening a file from the command line.
- CI runs all of the above, a licence scan, and the Windows build and smoke tests.
