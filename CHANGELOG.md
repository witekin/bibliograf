# Changelog

All notable, user-facing changes to Bibliograf are recorded here. It is a
high-level summary; the format loosely follows Keep a Changelog.

## 0.53 — 2026-08-25

### Added
- Send feedback without leaving the app: a "Feedback" link in the footer opens
  ready-made forms for reporting a bug or suggesting an idea on GitHub, plus a
  plain e-mail address for anything else. The app only opens the form or your
  mail program — nothing is sent on its own, and nothing from your sheet is
  attached.
- The browser version points you to the offline Windows app with a clear banner;
  dismiss it and it moves into "How it works", which now also remembers whether
  you have collapsed it.

### Changed
- "How it works" is now a short set of numbered steps — in both the app and the
  browser — instead of a wall of text.
- The Cite Them Right style is named "Harvard - Cite Them Right 13", so the
  referencing style is clear at a glance.
- A tidier footer.

## 0.52 — 2026-08-18

### Added
- The desktop app can check for a newer version on startup — strictly opt-in: it
  asks once the first time and stays off until you agree, with a toggle in Settings.
  It is the only network connection; nothing else ever leaves your computer.
- The desktop app now shows the finished bibliography on the page (the same preview
  the browser app has), so you can glance at the result without opening Word.
- Choosing the working folder in the desktop app uses the native Windows dialog
  (address bar, places pane, type-to-search) instead of an in-page list.
- The downloaded Windows app is named with its version (Bibliograf-0.52.exe) and
  carries version details in its file Properties.

### Changed
- Tidier finished-file card: "Open in Word" is the one prominent button, with
  Download and "Open in Explorer" as compact icons; the redundant save-path line is
  gone (the folder is already shown at the top).
- Click a file name to open it — the .docx in Word, the sheet in Excel.
- The "different header language" prompt is shorter and clearer about what a relabel
  changes (column headers, type, yes/no and notes) and what it leaves exactly as it
  is (your titles, authors and typed-in text).
- Smoother redraw of the app's logo mark.

### Fixed
- Opening a file or folder no longer reloads the page and hides the preview.
- "Open in Explorer" brings the folder window to the front, even when Explorer was
  already open.
- After you close and restart the desktop app, a browser tab left open comes back to
  life on its own instead of getting stuck on a "stopped" message.
- The desktop page says plainly when the program window was closed, and clears the
  "open in Excel" warning once you close Excel.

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
