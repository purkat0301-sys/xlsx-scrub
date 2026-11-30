# Changelog

## 0.2.0 - 2026-11-30

- Revision history (shared workbooks): editor names in `xl/revisions/revisionHeaders.xml`, `userNames.xml` and comment revisions in `revisionLog*.xml` are replaced by `Editor 1`, `Editor 2`, ... The same person gets the same label in every part. With `--dates`, revision timestamps are reset. Cell contents stored in the history are left alone.
- Custom workbook views named `<editor> - Personal View` are renamed to match.
- Other `xl/revisions/` parts are still reported only.
- Corpus eval re-run: 332/332 unchanged checks, 324/324 openpyxl, 100/100 LibreOffice. Files with a removed value still in the XML: 34 → 33.

## 0.1.0 - 2026-11-29

- `scan`: list the people, company, path and thumbnail metadata in an .xlsx, and what `clean` would change (exit 1 if anything).
- `clean`: blank creator, last-modified-by, company, manager, hyperlink base; remove custom properties, the saved-in folder (`absPath`), `fileSharing userName` and the thumbnail; replace comment authors and anonymise `persons`.
- `--text` also blanks title, subject, description, keywords, category. `--dates` resets created / modified / printed dates.
- Report only: hidden sheets, printer settings, external links to local paths, revision history.
- Untouched parts stay byte-identical; output is written atomically; `--in-place` is explicit.
- Checked on 353 real workbooks against openpyxl and LibreOffice. See docs/EVAL.md.
