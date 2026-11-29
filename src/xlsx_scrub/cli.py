"""Command line: scan, clean."""
from __future__ import annotations

import argparse
import os
import sys
import tempfile
from pathlib import Path

from . import __version__
from .core import Finding, Options, ScrubError, clean, scan


def _opts(a) -> Options:
    return Options(text=a.text, dates=a.dates, keep_thumbnail=a.keep_thumbnail)


def _add_opts(p) -> None:
    p.add_argument("--text", action="store_true", help="also blank title, subject, description, keywords, category")
    p.add_argument("--dates", action="store_true", help="also reset created / modified / last-printed dates to 2000-01-01")
    p.add_argument("--keep-thumbnail", action="store_true", help="do not remove the embedded thumbnail")
    p.add_argument("--redact", action="store_true", help="do not print the values that were found")


def cmd_scan(a) -> int:
    worst = 0
    for f in a.files:
        try:
            found = scan(f, _opts(a))
        except ScrubError as e:
            print(f"error: {e}", file=sys.stderr)
            worst = max(worst, 2)
            continue
        fixable = [x for x in found if x.fixable]
        print(f"{f}: {len(fixable)} thing(s) clean would change, {len(found) - len(fixable)} reported only")
        for x in found:
            print(f"  {x.line(not a.redact)}")
        if fixable:
            worst = max(worst, 1)
    return worst


def cmd_clean(a) -> int:
    src = Path(a.input)
    if a.in_place:
        dst = src
    elif a.output:
        dst = Path(a.output)
        if dst.resolve() == src.resolve():
            print("error: the output is the input; use --in-place if you mean it", file=sys.stderr)
            return 2
    else:
        print("error: give an output file or --in-place", file=sys.stderr)
        return 2
    try:
        found = clean(src, dst, _opts(a))
    except ScrubError as e:
        print(f"error: {e}", file=sys.stderr)
        return 2
    fixed = [x for x in found if x.fixable]
    print(f"{src} -> {dst}: removed {len(fixed)} thing(s)")
    for x in found:
        print(f"  {x.line(not a.redact)}")
    return 0


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="xlsx-scrub", description="Remove identifying metadata from .xlsx files.")
    p.add_argument("--version", action="version", version=f"xlsx-scrub {__version__}")
    sub = p.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("scan", help="list identifying metadata; exit 1 if clean would change something")
    s.add_argument("files", nargs="+")
    _add_opts(s)
    s.set_defaults(fn=cmd_scan)
    c = sub.add_parser("clean", help="write a cleaned copy")
    c.add_argument("input")
    c.add_argument("output", nargs="?")
    c.add_argument("--in-place", action="store_true")
    _add_opts(c)
    c.set_defaults(fn=cmd_clean)
    a = p.parse_args(argv)
    return a.fn(a)


if __name__ == "__main__":
    raise SystemExit(main())
