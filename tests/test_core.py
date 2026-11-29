import zipfile

import pytest

from make import FULL, build
from xlsx_scrub import Options, ScrubError, clean, scan


def fields(found):
    return {(f.part, f.field) for f in found}


def test_scan_finds_everything(tmp_path):
    f = build(tmp_path / "a.xlsx")
    found = scan(f)
    got = fields(found)
    assert ("docProps/core.xml", "dc:creator") in got
    assert ("docProps/core.xml", "cp:lastModifiedBy") in got
    assert ("docProps/app.xml", "Company") in got and ("docProps/app.xml", "Manager") in got
    assert ("docProps/custom.xml", "custom property") in got
    assert ("xl/workbook.xml", "fileSharing userName") in got
    assert any(p == "xl/workbook.xml" and "absPath" in x for p, x in got)
    assert any(p == "docProps/thumbnail.jpeg" for p, _ in got)
    assert ("xl/comments1.xml", "comment author") in got
    assert ("xl/persons/person.xml", "person displayName") in got
    assert any("hidden sheet" in x for _, x in got)
    assert any("external link" in x for _, x in got)
    assert any("printer settings" in x for _, x in got)
    byfield = {(f.part, f.field): f.value for f in found}
    assert byfield[("docProps/core.xml", "cp:lastModifiedBy")] == "Lee & Co"  # XML entities are decoded
    assert byfield[("xl/workbook.xml", "fileSharing userName")] == "Dana Example"


def test_default_leaves_title_and_dates(tmp_path):
    f = build(tmp_path / "a.xlsx")
    got = fields(scan(f))
    assert ("docProps/core.xml", "dc:title") not in got and ("docProps/core.xml", "dcterms:created") not in got
    got = fields(scan(f, Options(text=True, dates=True)))
    assert ("docProps/core.xml", "dc:title") in got and ("docProps/core.xml", "dcterms:created") in got


def test_clean_output(tmp_path):
    src = build(tmp_path / "a.xlsx")
    dst = tmp_path / "b.xlsx"
    clean(src, dst)
    z = zipfile.ZipFile(dst)
    core = z.read("docProps/core.xml").decode()
    assert "Dana" not in core and "Lee" not in core and "<dc:creator></dc:creator>" in core
    assert "Q3 plan" in core and "2026-01-02T03:04:05Z" in core
    assert "Example Corp" not in z.read("docProps/app.xml").decode()
    assert "<Application>Microsoft Excel</Application>" in z.read("docProps/app.xml").decode()
    assert "<property" not in z.read("docProps/custom.xml").decode()
    wb = z.read("xl/workbook.xml").decode()
    assert "absPath" not in wb and "AlternateContent" not in wb and 'userName=""' in wb
    assert 'mc:Ignorable="x15ac"' in wb  # untouched, so the file stays valid
    assert "docProps/thumbnail.jpeg" not in z.namelist()
    assert "thumbnail" not in z.read("_rels/.rels").decode()
    assert "Dana" not in z.read("xl/comments1.xml").decode() and "<author>Author</author>" in z.read("xl/comments1.xml").decode()
    assert "tc={1234}" in z.read("xl/comments1.xml").decode()  # authorId order is kept
    p = z.read("xl/persons/person.xml").decode()
    assert "Dana" not in p and 'displayName="Person 1"' in p and "example.com" not in p
    assert z.testzip() is None


def test_untouched_parts_are_byte_identical(tmp_path):
    src = build(tmp_path / "a.xlsx")
    dst = tmp_path / "b.xlsx"
    clean(src, dst)
    a, b = zipfile.ZipFile(src), zipfile.ZipFile(dst)
    for name in ("xl/worksheets/sheet1.xml", "[Content_Types].xml", "xl/printerSettings/printerSettings1.bin",
                 "xl/externalLinks/_rels/externalLink1.xml.rels"):
        assert a.read(name) == b.read(name)
    assert [i.filename for i in b.infolist()] == [i.filename for i in a.infolist() if i.filename != "docProps/thumbnail.jpeg"]


def test_clean_is_idempotent_and_leaves_nothing_fixable(tmp_path):
    src = build(tmp_path / "a.xlsx")
    one, two = tmp_path / "b.xlsx", tmp_path / "c.xlsx"
    clean(src, one, Options(text=True, dates=True))
    assert not [f for f in scan(one, Options(text=True, dates=True)) if f.fixable]
    clean(one, two, Options(text=True, dates=True))
    a, b = zipfile.ZipFile(one), zipfile.ZipFile(two)
    assert a.namelist() == b.namelist() and all(a.read(n) == b.read(n) for n in a.namelist())
    core = a.read("docProps/core.xml").decode()
    assert "Q3 plan" not in core and "2000-01-01T00:00:00Z" in core


def test_keep_thumbnail(tmp_path):
    src = build(tmp_path / "a.xlsx")
    dst = tmp_path / "b.xlsx"
    clean(src, dst, Options(keep_thumbnail=True))
    assert "docProps/thumbnail.jpeg" in zipfile.ZipFile(dst).namelist()


def test_bom_and_missing_parts(tmp_path):
    parts = dict(FULL)
    parts["docProps/core.xml"] = b"\xef\xbb\xbf" + FULL["docProps/core.xml"].encode()
    for k in ("docProps/app.xml", "docProps/custom.xml", "xl/comments1.xml", "xl/persons/person.xml"):
        parts.pop(k)
    src = build(tmp_path / "a.xlsx", parts)
    dst = tmp_path / "b.xlsx"
    clean(src, dst)
    raw = zipfile.ZipFile(dst).read("docProps/core.xml")
    assert raw.startswith(b"\xef\xbb\xbf") and b"Dana" not in raw


def test_empty_values_are_not_reported(tmp_path):
    parts = dict(FULL)
    parts["docProps/core.xml"] = FULL["docProps/core.xml"].replace("Dana Example", "").replace("Lee &amp; Co", "")
    found = fields(scan(build(tmp_path / "a.xlsx", parts)))
    assert ("docProps/core.xml", "dc:creator") not in found


def test_refuses_bad_input(tmp_path):
    (tmp_path / "x.xlsx").write_bytes(b"not a zip")
    with pytest.raises(ScrubError, match="not a zip"):
        scan(tmp_path / "x.xlsx")
    with pytest.raises(ScrubError, match="xl/workbook.xml"):
        scan(build(tmp_path / "y.xlsx", {"a.txt": "hi"}))
    import warnings

    p = tmp_path / "dup.xlsx"
    with warnings.catch_warnings(), zipfile.ZipFile(p, "w") as z:
        warnings.simplefilter("ignore")
        z.writestr("xl/workbook.xml", "<workbook/>")
        z.writestr("xl/workbook.xml", "<workbook/>")
    with pytest.raises(ScrubError, match="twice"):
        scan(p)


def test_output_is_written_atomically(tmp_path):
    src = build(tmp_path / "a.xlsx")
    dst = tmp_path / "out.xlsx"
    dst.write_bytes(b"old")
    clean(src, dst)
    assert zipfile.is_zipfile(dst)
    assert sorted(p.name for p in tmp_path.iterdir()) == ["a.xlsx", "out.xlsx"]


def test_core_properties_without_a_prefix(tmp_path):
    core = ('<?xml version="1.0"?><coreProperties xmlns="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Dana Example</dc:creator><lastModifiedBy>Lee Sample</lastModifiedBy></coreProperties>')
    parts = dict(FULL)
    parts["docProps/core.xml"] = core
    src = build(tmp_path / "a.xlsx", parts)
    assert {f.value for f in scan(src) if f.part == "docProps/core.xml"} == {"Dana Example", "Lee Sample"}
    dst = tmp_path / "b.xlsx"
    clean(src, dst)
    text = zipfile.ZipFile(dst).read("docProps/core.xml").decode()
    assert "Dana" not in text and "Lee" not in text and "<lastModifiedBy></lastModifiedBy>" in text


def test_app_properties_with_a_prefix(tmp_path):
    app = ('<?xml version="1.0"?><ep:Properties xmlns:ep="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
           '<ep:Company>Example Corp</ep:Company></ep:Properties>')
    parts = dict(FULL)
    parts["docProps/app.xml"] = app
    assert [f.value for f in scan(build(tmp_path / "a.xlsx", parts)) if f.part == "docProps/app.xml"] == ["Example Corp"]


def test_revision_history_is_reported_but_not_changed(tmp_path):
    parts = dict(FULL)
    parts["xl/revisions/revisionHeaders.xml"] = '<headers xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><header userName="Sam Example"/></headers>'
    f = build(tmp_path / "r.xlsx", parts)
    found = [x for x in scan(f) if "revision history" in x.field]
    assert len(found) == 1 and not found[0].fixable
    out = tmp_path / "o.xlsx"
    clean(f, out)
    assert zipfile.ZipFile(out).read("xl/revisions/revisionHeaders.xml") == parts["xl/revisions/revisionHeaders.xml"].encode()
