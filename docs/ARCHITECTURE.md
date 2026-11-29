# Architecture

A short map of the code. The full plan lives outside the repository.

## Layout

```
apps/desktop            The Tauri 2 desktop app (Vite + React entry point)
  src-tauri             Rust shell: windows, commands, single instance, installer
  e2e                   Browser tests (Playwright)
packages/
  design-system         Colour, type and spacing tokens, themes, logo
  ui                    Ribbon, title bar, File menu, dialogs, status bar
  platform              The Platform interface and its Tauri, browser and test versions
  engine-client         Typed access to the Rust core, and the list of file formats
  shared-services       Preferences, recent files, autosave timer, crash recovery
  home                  The home screen
  writer, sheets, slides  The three workspaces
  app-shell             State, commands and the App component that joins it all up
crates/
  opc                   OOXML package (ZIP + parts + relationships) reader and writer
  ooxml                 Blank documents, file inspection, and the Word document model (word/)
  storage               Atomic file writes and the key-value settings store
  documents             What the app calls: inspect, create blank, save a copy, Writer sessions
  pdf                   PDF export from a display list (krilla), with font embedding
tests/corpus            Sample Office files and the manifest the round-trip test reads
scripts                 Licence scan
```

## Rules

- **The interface never talks to the operating system directly.** Everything
  goes through the `Platform` interface in `packages/platform`. The desktop app
  gets the Tauri version, tests get an in-memory one, and `pnpm dev` in a
  browser gets a browser one. A future web or Linux build adds a version of
  that interface, not changes to the interface code.
- **File formats live in Rust.** The TypeScript side never parses a document.
- **Nothing is lost on save.** A package is kept whole in memory, including
  parts the app does not understand, and written back in the same order.
- **Files are written atomically**: to a temporary file, flushed to disk, then
  renamed over the target.
- **Files from outside are untrusted.** The package reader enforces limits on
  entry count, part size, total size and compression ratio, rejects path
  traversal and duplicate names, and does not expand XML entities.
- **Nothing on screen does nothing.** See DEVELOPMENT_STATUS.md.

## How a file opens

1. A path arrives from the dialog, a drop, the command line, or a second launch
   (the single-instance plugin forwards it to the running app).
2. The shell calls the `inspect_file` command. Rust reads and validates the
   package and returns its kind, size and a summary.
3. The shell adds the document to its state, records it in recent files and
   saves the session so it can be recovered after a crash.

## How Writer edits a document

1. `writer_open` reads the package in Rust and turns `word/document.xml` into
   a JSON model (`crates/ooxml/src/word/model.rs`, mirrored in
   `packages/engine-client/src/word.ts`). Every top-level block carries `src`,
   the byte range it came from. Properties are kept as generic element trees,
   so nothing unknown is dropped.
2. `packages/writer/src/model/convert.ts` turns the model into a ProseMirror
   document. Anything the editor cannot edit becomes an opaque node that holds
   the original model.
3. The editor (`packages/writer/src/editor`) draws the document with CSS built
   from the file's styles, and `layout.ts` splits it into pages by measuring
   the rendered text and inserting spacers.
4. On save, top-level nodes that are the same objects as at load are sent as
   `{t: 'verbatim', src}`. Rust copies those bytes from the original file and
   writes only the rest, then saves the whole package atomically.
5. PDF export reads the positions of words, lines, borders and pictures from
   the rendered pages (`display.ts`) and sends that list to `crates/pdf`.
