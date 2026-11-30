> **You email a spreadsheet. It carries the author's name, the colleague who last saved it, your company, the folder `C:\Users\dana\Documents\Reports\` it lived in, and a little picture of the first sheet. How do you find all that, and strip it, without changing a single cell?**
> xlsx-scrub lists those metadata fields in an .xlsx, removes them, and leaves every other byte of the file as it was. Zero dependencies.

<div align="center">

# xlsx-scrub

**See what a spreadsheet says about you, then take it out.**

[![CI](https://github.com/purkat0301-sys/xlsx-scrub/actions/workflows/ci.yml/badge.svg)](https://github.com/purkat0301-sys/xlsx-scrub/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB.svg)](pyproject.toml)
[![Dependencies: 0](https://img.shields.io/badge/dependencies-0-brightgreen.svg)](pyproject.toml)

<img src="docs/scan.svg" alt="xlsx-scrub scan on an example workbook: company, manager, creator, last modified by, comment author, saved-in folder, hidden sheet, thumbnail" width="860">

<sub>Real output on the made-up workbook in <a href="examples">examples/</a> (names are invented). Made with <a href="https://github.com/purkat0301-sys/readme-shots">readme-shots</a>.</sub>

</div>

---

## Why

An .xlsx is a zip of XML files, and Excel writes who you are into several of them: `docProps/core.xml` (creator, last modified by), `docProps/app.xml` (company, manager), the saved-in folder in `workbook.xml`, comment authors, thread-comment `persons`, custom properties and a thumbnail of the first sheet. Sharing the file shares those.

## Quick start

```bash
pip install git+https://github.com/purkat0301-sys/xlsx-scrub

xlsx-scrub scan report.xlsx              # what is in there (exit 1 if clean would change something)
xlsx-scrub clean report.xlsx out.xlsx    # write a cleaned copy
xlsx-scrub clean report.xlsx --in-place  # or rewrite the file
xlsx-scrub clean report.xlsx out.xlsx --text --dates   # also title/subject/keywords and the dates
xlsx-scrub scan report.xlsx --redact     # list the fields without printing the values
```

<div align="center">
<img src="docs/clean.svg" alt="clean removes 7 things; scanning the result finds nothing left to fix and reports the hidden sheet" width="760">
</div>

## What it does

| removed or blanked | where |
|---|---|
| creator, last modified by | `docProps/core.xml` |
| company, manager, hyperlink base | `docProps/app.xml` |
| custom properties | `docProps/custom.xml` |
| the folder the file was saved in | `xl/workbook.xml` (`absPath`) |
| `fileSharing userName` | `xl/workbook.xml` |
| comment authors (replaced by `Author`) | `xl/comments*.xml`, `xl/comments/*.xml` |
| person names, user ids, provider ids | `xl/persons/*.xml` |
| revision-history editor names (replaced by `Editor 1`, `Editor 2`, ... consistently) and `<name> - Personal View` view names | `xl/revisions/*.xml`, `xl/workbook.xml` |
| thumbnail picture (and its relationship) | `docProps/thumbnail.*` |
| with `--text`: title, subject, description, keywords, category, status | `docProps/core.xml` |
| with `--dates`: created, modified, last printed set to 2000-01-01 | `docProps/core.xml` |

**Only reported, never changed:** hidden sheets, printer settings, external links that point at a local path, and any revision-history part other than headers, user names and revision logs. Cell values kept in the revision history are workbook content and are not changed.

Guarantees:

- Every part it does not edit is written back **byte for byte**. Cells, formulas, styles and sheets are not parsed or rewritten.
- Output is written to a temporary file and moved into place, so a crash does not leave a half-written file. `clean` refuses to overwrite its input unless you pass `--in-place`.
- Threaded-comment `tc={...}` author placeholders are left alone so comments stay attached to their threads.
- Not a zip, no `workbook.xml`, duplicate part names or a part over 1 GiB: it refuses with exit code 2.

## How it was checked

Every readable .xlsx in a folder of 353 real test workbooks (Apache POI's test data) was cleaned and then checked with openpyxl and LibreOffice.

<div align="center">
<img src="docs/eval.svg" alt="Evaluation: 332 of 332 untouched parts identical, 324 of 324 openpyxl cell comparisons identical, 100 of 100 LibreOffice CSV identical" width="760">
</div>

- 332 files cleaned (21 refused as not usable workbooks); 332 / 332 had every untouched part byte-identical, nothing left to fix and a second clean changed nothing.
- openpyxl read 324 originals and cleaned files: cells identical in 324 / 324, and none of the 252 files that had a creator or last-modified-by still had one.
- LibreOffice produced identical CSV for every sheet in a random sample of 100 / 100.
- **33 of 332 files (34 in 0.1.0) still contain a removed value somewhere else in the XML** (names inside comment text, cell strings or drawings; a product name in `app.xml`; a company name in an external-link path). "Clean" means the metadata fields are blank, not that no trace exists anywhere in the file. Details, limits and the first-run failures: [docs/EVAL.md](docs/EVAL.md).

## Other tools

Found by GitHub search on 2026-11-29, not run: [mat2](https://github.com/jvoisin/mat2) (a general metadata-removal tool for many formats), ExifTool (a metadata reader and writer), and several image-focused scrubbers. xlsx-scrub is narrower: only .xlsx, with a `scan` mode, a byte-identical guarantee for untouched parts, and a measured check on 353 workbooks.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md). MIT licensed.
