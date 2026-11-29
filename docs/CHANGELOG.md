# Changelog

All notable changes to Office Zero are recorded here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow
[Semantic Versioning](https://semver.org/).

## [Unreleased]

## [0.1.0] - not yet released

The foundation: Phase 0 and Phase 1 of the plan. No document editing yet.

### Added

- Desktop app for Windows 10 and 11 built with Tauri 2, React and a Rust core.
- Home screen with new blank document, spreadsheet and presentation, recent
  and pinned files, and search.
- Writer, Sheets and Slides shells with a ribbon, status bar, zoom and a
  workspace. Only working commands are shown.
- Light and dark themes, with an option to match Windows.
- Opening Office files through the file dialog, drag and drop, Explorer and
  the command line. Files are validated and summarised, not yet displayed.
- Save and Save as. Opened files are copied byte for byte.
- Each document can move to its own window.
- Recovery of open documents after a crash.
- Settings for theme, recovery interval and crash reports (off by default).
- NSIS installer with Start menu and desktop shortcuts, and file associations
  as opt-in checkboxes.
- Rust core: OOXML package reader and writer with safety limits, blank file
  generation, atomic file writes.
- Test corpus with round-trip checks, licence scan, and CI for Linux and Windows.
