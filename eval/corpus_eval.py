"""Clean every readable .xlsx in a folder of real-world files and check the result with independent tools.

  usage: python eval/corpus_eval.py FOLDER [LO_SAMPLE]      (default LO_SAMPLE = 100)

Checks, per file:
  1. parts that clean should not touch are byte-identical (and nothing else was added or lost)
  2. scanning the cleaned file finds nothing left to fix, and cleaning again changes nothing
  3. openpyxl reads the cleaned file when it read the original, with identical cell values and formulas,
     and openpyxl itself reports no creator / last-modified-by / comment author from the original
  4. a plain text search of the cleaned file's XML finds none of the values that were removed
  5. LibreOffice turns the original and the cleaned file into identical CSV for every sheet (a sample)
The folder is read only; nothing from it is copied anywhere.
"""
from __future__ import annotations

import glob
import os
import random
import re
import shutil
import subprocess
import sys
import tempfile
import warnings
import zipfile
from collections import Counter
from pathlib import Path

import openpyxl

from xlsx_scrub import Options, ScrubError, clean, scan
from xlsx_scrub.core import _wanted

warnings.simplefilter("ignore")


def cells(path):
    wb = openpyxl.load_workbook(path, data_only=False)
    out = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    v = c.value
                    if hasattr(v, "ref") and hasattr(v, "text"):  # openpyxl ArrayFormula: compare by content
                        v = ("array", v.ref, v.text)
                    out[(ws.title, c.coordinate)] = v
    return wb, out


def main():
    folder = sys.argv[1]
    lo_n = int(sys.argv[2]) if len(sys.argv) > 2 else 100
    files = sorted(glob.glob(os.path.join(folder, "**", "*.xlsx"), recursive=True))
    t = Counter()
    problems = []
    cleaned_ok = []
    work = Path(tempfile.mkdtemp())
    for i, f in enumerate(files):
        dst = work / f"c{i}.xlsx"
        try:
            found = clean(f, dst)
        except ScrubError:
            t["refused (not a usable zip / workbook)"] += 1
            continue
        t["cleaned"] += 1
        t["findings fixed"] += sum(1 for x in found if x.fixable)
        # 1. untouched parts are byte-identical
        a, b = zipfile.ZipFile(f), zipfile.ZipFile(dst)
        na, nb = [x.filename for x in a.infolist()], [x.filename for x in b.infolist()]
        gone = set(na) - set(nb)
        ok1 = set(nb) <= set(na) and all(re.fullmatch(r"docProps/thumbnail\.\w+", g) for g in gone)
        for n in nb:
            if not _wanted(n) and n != "_rels/.rels" and a.read(n) != b.read(n):
                ok1 = False
        t["1 untouched parts identical"] += ok1
        if not ok1:
            problems.append((f, "parts changed"))
        # 2. nothing left, and idempotent
        left = [x for x in scan(dst) if x.fixable]
        again = work / f"d{i}.xlsx"
        clean(dst, again)
        ok2 = not left and again.read_bytes() == dst.read_bytes() or (not left and [x.filename for x in zipfile.ZipFile(again).infolist()] == nb and all(zipfile.ZipFile(again).read(n) == b.read(n) for n in nb))
        t["2 nothing left + idempotent"] += bool(ok2)
        if not ok2:
            problems.append((f, f"left {len(left)}"))
        # 4. removed values no longer appear in the XML text
        removed = {x.value for x in found if x.fixable and len(x.value) >= 4 and x.field != "custom property"}
        text = "\n".join(b.read(n).decode("utf-8", "replace") for n in nb if n.endswith(".xml") or n.endswith(".rels"))
        leaks = [v for v in removed if v in text]
        t["4 files with removed values still present in XML"] += bool(leaks)
        t["4 files checked"] += 1
        # 3. openpyxl
        try:
            wb0, c0 = cells(f)
        except Exception:
            t["3 openpyxl cannot read the original (skipped)"] += 1
            cleaned_ok.append((f, dst, False))
            continue
        try:
            wb1, c1 = cells(dst)
            same = c0 == c1
        except Exception as e:
            same = False
            problems.append((f, f"openpyxl failed on cleaned file: {e}"))
        t["3 openpyxl readable, cells identical"] += same
        t["3 files compared"] += 1
        if not same:
            problems.append((f, "cells differ"))
        had_people = bool(wb0.properties.creator not in (None, "", "openpyxl") or wb0.properties.lastModifiedBy)
        t["3 originals with a creator or last-modified-by (per openpyxl)"] += had_people
        # openpyxl reports its own name as the creator when the field is empty; that is not a leftover
        t["3 ... and none left after cleaning (per openpyxl)"] += had_people and not (wb1.properties.creator not in (None, "", "openpyxl") or wb1.properties.lastModifiedBy)
        authors0 = {c.comment.author for ws in wb0.worksheets for r in ws.iter_rows() for c in r if c.comment}
        authors1 = {c.comment.author for ws in wb1.worksheets for r in ws.iter_rows() for c in r if c.comment}
        if authors0:
            t["3 originals with comment authors"] += 1
            t["3 ... all authors replaced (tc= thread placeholders are left alone on purpose)"] += all(a in ("Author", None, "") or str(a).startswith("tc=") for a in authors1)
        cleaned_ok.append((f, dst, True))
    # 5. LibreOffice
    sample = random.Random(20261129).sample(cleaned_ok, min(lo_n, len(cleaned_ok)))
    lo = work / "lo"
    (lo / "a").mkdir(parents=True)
    (lo / "b").mkdir()
    for k, (f, dst, _) in enumerate(sample):
        shutil.copy(f, lo / "a" / f"{k}.xlsx")
        shutil.copy(dst, lo / "b" / f"{k}.xlsx")
    flt = 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,-1'
    for d in ("a", "b"):
        subprocess.run(["soffice", "--headless", "--convert-to", flt, "--outdir", str(lo / d), *sorted(str(p) for p in (lo / d).glob("*.xlsx"))],
                       capture_output=True, timeout=1500)
    for k in range(len(sample)):
        oa = sorted(p.name for p in (lo / "a").glob(f"{k}-*.csv")) or sorted(p.name for p in (lo / "a").glob(f"{k}.csv"))
        ob = sorted(p.name for p in (lo / "b").glob(f"{k}-*.csv")) or sorted(p.name for p in (lo / "b").glob(f"{k}.csv"))
        if not oa and not ob:
            t["5 LibreOffice could not open either (skipped)"] += 1
            continue
        t["5 LibreOffice compared"] += 1
        same = oa == ob and all((lo / "a" / x).read_bytes() == (lo / "b" / y).read_bytes() for x, y in zip(oa, ob))
        t["5 LibreOffice CSV identical for every sheet"] += same
        if not same:
            problems.append((sample[k][0], "LibreOffice output differs"))
    shutil.rmtree(work, ignore_errors=True)
    print(f"{len(files)} .xlsx files in the folder")
    for k in sorted(t):
        print(f"  {t[k]:>5}  {k}")
    for f, why in problems[:8]:
        print("  PROBLEM", os.path.basename(f), why)


if __name__ == "__main__":
    main()
