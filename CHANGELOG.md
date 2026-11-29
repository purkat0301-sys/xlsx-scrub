# Changelog

## 0.1.0 - 2026-11-29

- `scan`: list the people, company, path and thumbnail metadata in an .xlsx, and what `clean` would change (exit 1 if anything).
- `clean`: blank creator, last-modified-by, company, manager, hyperlink base; remove custom properties, the saved-in folder (`absPath`), `fileSharing userName` and the thumbnail; replace comment authors and anonymise `persons`.
- `--text` also blanks title, subject, description, keywords, category. `--dates` resets created / modified / printed dates.
- Report only: hidden sheets, printer settings, external links to local paths, revision history.
- Untouched parts stay byte-identical; output is written atomically; `--in-place` is explicit.
- Checked on 353 real workbooks against openpyxl and LibreOffice. See docs/EVAL.md.
