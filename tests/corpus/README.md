# Compatibility corpus

Real document files that Office Zero must open and save without losing anything.

`manifest.json` lists every file with the application that opens it and the
program that produced it. The runner in `crates/ooxml/tests/corpus.rs` opens
each one, saves it untouched and checks that every part inside comes through
byte for byte, in the same order. Run it with:

    cargo test -p oz-ooxml --test corpus

## What is here

| Folder         | Made with                                   |
| -------------- | ------------------------------------------- |
| `office-zero/` | Office Zero's own blank documents           |
| `python/`      | python-docx, openpyxl and python-pptx       |
| `libreoffice/` | The same content opened and saved by LibreOffice |

The `python/` and `libreoffice/` files are produced by `tools/make_samples.py`.
`features.docx` exercises Writer: formatting, lists, a table with merged cells,
a picture, a link, a tracked change, a bookmark, a page break, a landscape
section and a header and footer with page numbers.

Word files are also checked by `cargo test -p oz-ooxml --test word`: each one is
saved untouched (the document part must not change) and with every block
rewritten (it must read back the same). The JSON in `apps/desktop/e2e/fixtures`
is the core's reading of two of these files, for the browser tests; refresh it
with `cargo run -p oz-ooxml --example dump_word -- <file.docx>`.
Their content is invented for this corpus and is released under CC0.

## What is missing

There are no files made by Microsoft Word, Excel or PowerPoint yet. Those are
the files that matter most, and they cannot be generated here: they need to be
saved from real copies of Office and added by someone who has the right to
share them.

To add one:

1. Make sure the content is yours to publish and holds nothing private. Check
   the document properties too, which often carry a name and a company.
2. Put it in a folder named for the producer, for example `word-365/`.
3. Add an entry to `manifest.json` with the exact application and version.
4. Run the corpus test.

A feature is only listed as supported in `docs/DEVELOPMENT_STATUS.md` once it
passes against this corpus.
