# How xlsx-scrub was checked

Short version: every readable `.xlsx` in a folder of 353 real test workbooks (Apache POI's test data, Apache-2.0, kept outside this repo) was cleaned, then checked by this project's own byte comparison, by openpyxl, and by LibreOffice. The numbers are copied from [eval-output.txt](eval-output.txt), the saved output of [`eval/corpus_eval.py`](../eval/corpus_eval.py).

## What was run

```
python eval/corpus_eval.py <folder of Apache POI test files> 100
```

| step | result | judge |
|---|---|---|
| files in the folder | 353 | |
| refused (not a usable zip or workbook) | 21 | this tool, by design (not a zip, or no workbook.xml) |
| cleaned | 332 | |
| findings fixed | 815 | |
| every part we did not mean to change is byte-identical | 332 / 332 | byte comparison, per zip member |
| scanning the cleaned file finds nothing left to fix, and cleaning it again changes nothing | 332 / 332 | this tool's own `scan` (not independent) |
| cells identical after cleaning | 324 / 324 | openpyxl (it cannot open 8 of the originals; those are skipped) |
| files that had a creator or last-modified-by | 252, **none left** after cleaning | openpyxl |
| files with comment authors | 24; all authors replaced | openpyxl (`tc={...}` thread placeholders are left on purpose; 2 files have only those) |
| LibreOffice turns original and cleaned file into identical CSV, every sheet | 100 / 100 | LibreOffice 25 headless, a random sample of the cleaned files (seed 20261129) |
| files where a removed value still appears somewhere else in the XML | 33 of 332 (34 in 0.1.0) | text search (see below) |

## What the "33 files" are

After cleaning, the removed values are searched for as plain text in every XML part. In 33 files (34 in 0.1.0) some value is still present. I looked at which parts hold them (by count, not reading each file):

- comment text bodies and cell strings or drawings that happen to contain a person's or company's name (the content of the workbook, not metadata; not touched);
- `docProps/app.xml` where the removed value is also a product name, for example a creator called "Apache POI" next to `<Application>Apache POI</Application>`;
- `docProps/core.xml` where the same value is in the title or description (use `--text`);
- a company name inside the path of an external link target (reported, not rewritten);
- one workbook with revision tracking: its `workbook.xml` and `xl/revisions/` parts store editor names. This was found by this check. In 0.1.0 revision history was only reported. Since 0.2.0 the editor names there, and the "<name> - Personal View" view in `workbook.xml`, are replaced, and the re-run on 2026-11-30 counts 33 files instead of 34 (eval-output.txt).

So "clean" means "the metadata fields this tool knows are blank", not "no trace of the person anywhere in the file".

## Limits

- The corpus is a set of test files made for a spreadsheet library. It over-represents odd and broken files and under-represents ordinary Excel-saved reports. It is not a measure of how common each leak is.
- openpyxl and LibreOffice check that the workbook still *reads* the same. Neither checks that a leak is gone; that is the text search above.
- Excel itself was not available, so no file was opened in Excel.
- Digital signatures and macro-enabled files (`.xlsm`) were not tested.
- Cell contents, sheet names, headers and footers, defined names, comment text, pictures and their own metadata (EXIF inside images), and hidden sheets are never changed.
- The thumbnail, custom properties, comment authors, `persons`, absolute path and `fileSharing userName` are the fields this tool handles. Anything else Excel may store is not covered.

## First-run failures and what changed

1. The first scan crashed on a corrupt zip member. Reads are now wrapped, only the parts of interest are read, and bad input exits with code 2.
2. A cleaned file re-reported the anonymised `persons` user ids as findings. They are now recognised as clean.
3. Thread-comment authors (`tc={GUID}`) were being replaced, which would break their link to the thread. They are now left alone.
4. Comment parts written by openpyxl live in `xl/comments/comment1.xml` and were missed; the pattern now covers both locations.
5. Files whose `core.xml` uses the default namespace (`<lastModifiedBy>` with no prefix) or whose `app.xml` uses a prefix were missed. Tags are now matched by local name with any prefix. The corpus has such files; made-up tests were added for both.
6. The openpyxl comparison first counted array formulas as different cells (it compares objects). It now compares the range and text.
7. openpyxl reports `openpyxl` as the creator when the field is empty; that is no longer counted as a leftover.
8. The residual-value search showed revision history can hold editor names. `scan` now reports it.
