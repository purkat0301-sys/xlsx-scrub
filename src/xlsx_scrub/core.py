"""Find and remove identifying metadata in .xlsx files (zip + XML, standard library only)."""
from __future__ import annotations

import os
import re
import tempfile
import zipfile
import zlib
from dataclasses import dataclass
from pathlib import Path

MAX_PART = 1 << 30


class ScrubError(ValueError):
    """The file is not a usable .xlsx (zip)."""


@dataclass(frozen=True)
class Finding:
    part: str
    field: str
    value: str
    fixable: bool = True

    def line(self, show_values: bool = True) -> str:
        v = f" = {self.value!r}" if show_values and self.value else ""
        return f"{self.part}: {self.field}{v}{'' if self.fixable else '  (reported only)'}"


@dataclass
class Options:
    text: bool = False  # also blank title, subject, description, keywords, category, status
    dates: bool = False  # also reset created / modified / last printed dates
    keep_thumbnail: bool = False


_CORE_PEOPLE = ("dc:creator", "cp:lastModifiedBy")
_CORE_TEXT = ("dc:title", "dc:subject", "dc:description", "cp:keywords", "cp:category", "cp:contentStatus")
_CORE_DATES = ("dcterms:created", "dcterms:modified", "cp:lastPrinted")
_APP = ("Company", "Manager", "HyperlinkBase")
_FIXED_DATE = "2000-01-01T00:00:00Z"
_USERISH = re.compile(r"(?:[A-Za-z]:\\Users\\|/Users/|/home/|\\\\)[^\\/\s\"<>]+", re.I)


def _tag_re(tag: str) -> re.Pattern:
    """An element by its local name, whatever namespace prefix the file uses (or none)."""
    local = re.escape(tag.split(":")[-1])
    pre = r"(?:[A-Za-z_][\w.-]*:)?"
    return re.compile(rf"(<{pre}{local}(?:\s[^>]*)?>)(.*?)(</{pre}{local}>)", re.S)


def _unescape(s: str) -> str:
    return s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace("&apos;", "'").replace("&amp;", "&")


def _raw(zf: zipfile.ZipFile, name: str) -> bytes:
    try:
        return zf.read(name)
    except KeyError:
        raise ScrubError(f"no part {name}") from None
    except (zipfile.BadZipFile, zlib.error, EOFError, NotImplementedError, RuntimeError, OSError) as e:
        raise ScrubError(f"{zf.filename}: part {name} cannot be read ({e})") from e


def _read(zf: zipfile.ZipFile, name: str) -> str | None:
    raw = _raw(zf, name)
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return None
    return raw.decode("utf-8-sig", "replace")


def _wanted(name: str) -> bool:
    return (name in ("docProps/core.xml", "docProps/app.xml", "docProps/custom.xml", "xl/workbook.xml")
            or re.fullmatch(r"xl/(?:comments\d*|comments/[^/]+)\.xml", name) is not None
            or re.fullmatch(r"xl/persons/[^/]+\.xml", name) is not None)


def _open(path) -> zipfile.ZipFile:
    try:
        zf = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError) as e:
        raise ScrubError(f"{path}: not a zip file ({e})") from e
    names = [i.filename for i in zf.infolist()]
    if len(names) != len(set(names)):
        raise ScrubError(f"{path}: the zip lists the same part name twice")
    if any(i.file_size > MAX_PART for i in zf.infolist()):
        raise ScrubError(f"{path}: a part is larger than 1 GiB")
    if "xl/workbook.xml" not in names:
        raise ScrubError(f"{path}: no xl/workbook.xml, not an .xlsx workbook")
    return zf


def _core_fields(opts: Options) -> tuple:
    return _CORE_PEOPLE + (_CORE_TEXT if opts.text else ()) + (_CORE_DATES if opts.dates else ())


def _rewrite(name: str, text: str, opts: Options) -> tuple[str, list[Finding]]:
    """Return the cleaned text of one part and what was found in it."""
    found: list[Finding] = []
    out = text
    if name == "docProps/core.xml":
        for tag in _core_fields(opts):
            def sub(m, tag=tag):
                val = _unescape(m.group(2)).strip()
                new = _FIXED_DATE if tag in _CORE_DATES else ""
                if val and val != new:
                    found.append(Finding(name, tag, val))
                return m.group(1) + new + m.group(3)
            out = _tag_re(tag).sub(sub, out)
    elif name == "docProps/app.xml":
        for tag in _APP:
            def sub(m, tag=tag):
                val = _unescape(m.group(2)).strip()
                if val:
                    found.append(Finding(name, tag, val))
                return m.group(1) + m.group(3)
            out = _tag_re(tag).sub(sub, out)
    elif name == "docProps/custom.xml":
        def sub(m):
            nm = re.search(r'name="([^"]*)"', m.group(0))
            found.append(Finding(name, "custom property", _unescape(nm.group(1)) if nm else ""))
            return ""
        out = re.sub(r"<property\b[^>]*?(?:/>|>.*?</property>)", sub, out, flags=re.S)
    elif name == "xl/workbook.xml":
        ac = re.compile(r"<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<x15ac:absPath\b([^>]*?)/>\s*</mc:Choice>\s*</mc:AlternateContent>", re.S)

        def sub(m):
            u = re.search(r'url="([^"]*)"', m.group(1))
            found.append(Finding(name, "absPath (folder the file was saved in)", _unescape(u.group(1)) if u else ""))
            return ""
        out = ac.sub(sub, out)
        if "absPath" in out:
            u = re.search(r'<x15ac:absPath[^>]*url="([^"]*)"', out)
            found.append(Finding(name, "absPath (folder the file was saved in)", _unescape(u.group(1)) if u else "", fixable=False))

        def fs(m):
            if m.group(2):
                found.append(Finding(name, "fileSharing userName", _unescape(m.group(2))))
            return m.group(1) + '""'
        out = re.sub(r'(<fileSharing\b[^>]*?\buserName=)"([^"]*)"', fs, out)
        for hm in re.finditer(r'<sheet\b[^>]*?\bstate="(hidden|veryHidden)"[^>]*>', out):
            nm = re.search(r'name="([^"]*)"', hm.group(0))
            found.append(Finding(name, f"{hm.group(1)} sheet", _unescape(nm.group(1)) if nm else "", fixable=False))
    elif re.fullmatch(r"xl/(?:comments\d*|comments/[^/]+)\.xml", name):
        def sub(m):
            val = _unescape(m.group(2)).strip()
            if val.startswith("tc="):  # the link from a legacy comment to its threaded comment; not a name
                return m.group(0)
            if val and val != "Author":
                found.append(Finding(name, "comment author", val))
            return m.group(1) + ("Author" if val else "") + m.group(3)
        out = _tag_re("author").sub(sub, out)
    elif re.fullmatch(r"xl/persons/[^/]+\.xml", name):
        counter = [0]

        def sub(m):
            counter[0] += 1
            tag = m.group(0)
            dn = re.search(r'displayName="([^"]*)"', tag)
            if dn and dn.group(1) != f"Person {counter[0]}":
                found.append(Finding(name, "person displayName", _unescape(dn.group(1))))
            tag = re.sub(r'displayName="[^"]*"', f'displayName="Person {counter[0]}"', tag)
            for attr in ("userId", "providerId"):
                am = re.search(rf'{attr}="([^"]*)"', tag)
                if am and am.group(1) and am.group(1) not in ("None", f"user{counter[0]}"):
                    found.append(Finding(name, f"person {attr}", _unescape(am.group(1))))
                tag = re.sub(rf'{attr}="[^"]*"', f'{attr}="None"' if attr == "providerId" else f'{attr}="user{counter[0]}"', tag)
            return tag
        out = re.sub(r"<person\b[^>]*>", sub, out)
    return out, found


def _report_only(zf: zipfile.ZipFile) -> list[Finding]:
    found: list[Finding] = []
    for info in zf.infolist():
        n = info.filename
        if n.startswith("xl/printerSettings/"):
            found.append(Finding(n, "printer settings (may hold a printer or user name)", "", fixable=False))
        elif n.startswith("xl/revisions/") and n.endswith("revisionHeaders.xml"):
            found.append(Finding(n, "revision history (holds the names of everyone who edited)", "", fixable=False))
        elif n.startswith("xl/externalLinks/_rels/") and n.endswith(".rels"):
            text = _read(zf, n) or ""
            for t in re.findall(r'Target="([^"]*)"', text):
                t = _unescape(t)
                if _USERISH.search(t) or re.match(r"^(?:file:|[A-Za-z]:\\|/)", t):
                    found.append(Finding(n, "external link to a local path", t, fixable=False))
    return found


def _thumbs(zf: zipfile.ZipFile) -> list[str]:
    return [i.filename for i in zf.infolist() if re.match(r"docProps/thumbnail\.[A-Za-z0-9]+$", i.filename)]


def scan(path, opts: Options | None = None) -> list[Finding]:
    """Everything `clean` would change, plus things it only reports."""
    opts = opts or Options()
    zf = _open(path)
    with zf:
        found: list[Finding] = []
        for info in zf.infolist():
            text = _read(zf, info.filename) if _wanted(info.filename) else None
            if text is not None:
                found += _rewrite(info.filename, text, opts)[1]
        if not opts.keep_thumbnail:
            found += [Finding(t, "embedded thumbnail picture of the first sheet", "") for t in _thumbs(zf)]
        return found + _report_only(zf)


def _drop_thumbnail_refs(rels: str) -> str:
    return re.sub(r"<Relationship\b[^>]*?/thumbnail\"[^>]*?/>|<Relationship\b[^>]*?Type=\"[^\"]*/thumbnail\"[^>]*?/>", "", rels)


def clean(src, dst, opts: Options | None = None) -> list[Finding]:
    """Write a cleaned copy of `src` to `dst`. Parts that need no change are copied byte for byte."""
    opts = opts or Options()
    zin = _open(src)
    found: list[Finding] = []
    with zin:
        thumbs = set() if opts.keep_thumbnail else set(_thumbs(zin))
        dst = Path(dst)
        fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=str(dst.parent))
        os.close(fd)
        try:
            with zipfile.ZipFile(tmp, "w") as zout:
                for info in zin.infolist():
                    if info.filename in thumbs:
                        found.append(Finding(info.filename, "embedded thumbnail picture of the first sheet", ""))
                        continue
                    raw = _raw(zin, info.filename)
                    new = raw
                    if _wanted(info.filename) or info.filename == "_rels/.rels":
                        text = _read(zin, info.filename)
                        if text is not None:
                            bom = raw.startswith(b"\xef\xbb\xbf")
                            cleaned, f = _rewrite(info.filename, text, opts) if info.filename.endswith(".xml") else (text, [])
                            if thumbs and info.filename == "_rels/.rels":
                                cleaned = _drop_thumbnail_refs(cleaned)
                            found += f
                            if cleaned != text:
                                new = (b"\xef\xbb\xbf" if bom else b"") + cleaned.encode("utf-8")
                    zi = zipfile.ZipInfo(info.filename, info.date_time)
                    zi.compress_type = info.compress_type
                    zi.external_attr = info.external_attr
                    zi.create_system = info.create_system
                    zout.writestr(zi, new)
            os.replace(tmp, dst)
        except BaseException:
            if os.path.exists(tmp):
                os.unlink(tmp)
            raise
    return found + _report_only(_open(src))
