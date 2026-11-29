# Office Zero

A free, open-source office suite for Windows: Writer, Sheets and Slides, working
with Microsoft Office files (.docx, .xlsx, .pptx).

**Office Zero is at an early stage and cannot edit documents yet.** Today it is
the foundation: the app, home screen, the three app shells and safe file
handling. See [docs/DEVELOPMENT_STATUS.md](docs/DEVELOPMENT_STATUS.md) for an
honest record of what works.

## Building from source

You need [Node.js 22+](https://nodejs.org), [pnpm 10](https://pnpm.io),
[Rust](https://rustup.rs) and the
[Tauri prerequisites](https://tauri.app/start/prerequisites/) for your system.

```sh
pnpm install
pnpm desktop          # run the desktop app with live reload
pnpm dev              # run the interface alone in a browser at localhost:1420
pnpm build:desktop    # build the app and the Windows installer
```

## Checks

```sh
pnpm check                                   # format, lint, types, tests, licence scan
pnpm test:e2e                                # browser tests
cargo test --workspace                       # Rust tests, including the file corpus
cargo clippy --workspace --all-targets -- -D warnings
pnpm licence-notices                         # regenerate THIRD_PARTY_NOTICES.txt after changing dependencies
```

## Documentation

- [Development status](docs/DEVELOPMENT_STATUS.md)
- [Architecture](docs/ARCHITECTURE.md)
- [Distribution and signing](docs/DISTRIBUTION.md)
- [Changelog](docs/CHANGELOG.md)

## Licence

[Mozilla Public License 2.0](LICENSE). Third-party components are listed in
[THIRD_PARTY_NOTICES.txt](THIRD_PARTY_NOTICES.txt).

Office Zero is not affiliated with or endorsed by Microsoft. Microsoft, Windows,
Word, Excel and PowerPoint are trademarks of the Microsoft group of companies.
