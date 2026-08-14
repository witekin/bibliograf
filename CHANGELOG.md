# Changelog

All notable, user-facing changes to Bibliograf are recorded here. It is a
high-level summary; the format loosely follows Keep a Changelog.

## 0.51 — 2026-08-14

### Added
- One "save the working sheet" button, shown in both the browser and desktop
  apps whenever the open sheet has unsaved work — pending notes, a changed
  style, or an in-place format conversion or language switch.

### Changed
- Style names now read "SGH - …", and the style and file controls fit narrow
  and mobile screens.
- The browser app opens on a default style and remembers the one you used last.
- Downloaded file names stay tidy: a stable base name plus a timestamp, instead
  of a suffix that grew with every operation.

### Fixed
- Re-uploading a sheet whose language was switched no longer stacks language
  tags in its name; a genuine year such as "(2020)" in a file name is kept.
- The desktop app now works in its own folder by default and no longer prints a
  harmless startup warning.

## 0.5 — 2026-08-14

Initial public release. Build a bibliography (Word .docx and Markdown) from an
Excel sheet using swappable style profiles — as a portable Windows app and a
fully in-browser app. No accounts, no uploads: your data never leaves your
machine.
