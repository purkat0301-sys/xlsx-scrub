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


NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
REV = {
    "xl/revisions/revisionHeaders.xml": f'<headers {NS} guid="{{G}}"><header guid="{{A}}" dateTime="2026-03-01T09:00:00" userName="Sam Example" r:id="rId1"/>'
                                         f'<header guid="{{B}}" dateTime="2026-03-02T10:00:00" userName="Kim &amp; Co" r:id="rId2"/>'
                                         f'<header guid="{{C}}" dateTime="2026-03-03T11:00:00" userName="Sam Example" r:id="rId3"/></headers>',
    "xl/revisions/userNames.xml": f'<users {NS} count="2"><userInfo guid="{{U1}}" name="Kim &amp; Co" id="1" dateTime="2026-03-02T10:00:00"/>'
                                  f'<userInfo guid="{{U2}}" name="Sam Example" id="2" dateTime="2026-03-01T09:00:00"/></users>',
    "xl/revisions/revisionLog2.xml": f'<revisions {NS}><rcmt sheetId="1" cell="A1" guid="{{X}}" action="add" author="Kim &amp; Co" newLength="4"/></revisions>',
    "xl/revisions/revisionLog1.xml": f'<revisions {NS}><rcc rId="1" sId="1"><nc r="A1" t="inlineStr"><is><t>Sam Example</t></is></nc></rcc></revisions>',
}


def rev_file(tmp_path):
    parts = dict(FULL)
    parts.update(REV)
    return build(tmp_path / "r.xlsx", parts)


def test_revision_editor_names_are_replaced_consistently(tmp_path):
    f = rev_file(tmp_path)
    found = [x for x in scan(f) if x.part.startswith("xl/revisions/")]
    assert {(x.field, x.value) for x in found} == {
        ("revision header userName", "Sam Example"), ("revision header userName", "Kim & Co"),
        ("revision userInfo name", "Sam Example"), ("revision userInfo name", "Kim & Co"), ("revision rcmt author", "Kim & Co")}
    assert all(x.fixable for x in found)
    out = tmp_path / "o.xlsx"
    clean(f, out)
    z = zipfile.ZipFile(out)
    hdr = z.read("xl/revisions/revisionHeaders.xml").decode()
    assert [m for m in __import__("re").findall(r'userName="([^"]*)"', hdr)] == ["Editor 1", "Editor 2", "Editor 1"]
    users = z.read("xl/revisions/userNames.xml").decode()
    assert 'name="Editor 2" id="1"' in users and 'name="Editor 1" id="2"' in users  # same person, same label
    assert 'author="Editor 2"' in z.read("xl/revisions/revisionLog2.xml").decode()
    assert "2026-03-01T09:00:00" in hdr  # dates only with --dates
    # cell contents of the history are data, not metadata: left alone
    assert z.read("xl/revisions/revisionLog1.xml") == REV["xl/revisions/revisionLog1.xml"].encode()
    assert [x for x in scan(out) if x.part.startswith("xl/revisions/")] == []
    out2 = tmp_path / "o2.xlsx"
    clean(out, out2)
    assert all(zipfile.ZipFile(out2).read(n) == z.read(n) for n in z.namelist())


def test_revision_dates_reset_with_dates_option(tmp_path):
    out = tmp_path / "o.xlsx"
    found = clean(rev_file(tmp_path), out, Options(dates=True))
    assert sum(x.field.endswith("dateTime") for x in found) == 5
    hdr = zipfile.ZipFile(out).read("xl/revisions/revisionHeaders.xml").decode()
    assert hdr.count('dateTime="2000-01-01T00:00:00"') == 3


def test_unknown_revision_part_is_reported(tmp_path):
    parts = dict(FULL)
    parts["xl/revisions/somethingElse.xml"] = "<x/>"
    found = [x for x in scan(build(tmp_path / "r.xlsx", parts)) if x.part.startswith("xl/revisions/")]
    assert len(found) == 1 and not found[0].fixable



def test_personal_view_named_after_editor(tmp_path):
    parts = dict(FULL)
    parts.update(REV)
    parts["xl/workbook.xml"] = parts["xl/workbook.xml"].replace(
        "</workbook>", '<customWorkbookViews><customWorkbookView name="Sam Example - Personal View" guid="{V}"/>'
        '<customWorkbookView name="Print layout" guid="{W}"/></customWorkbookViews></workbook>')
    assert "customWorkbookView" in parts["xl/workbook.xml"]
    f = build(tmp_path / "v.xlsx", parts)
    assert ("xl/workbook.xml", "custom view named after an editor") in fields(scan(f))
    out = tmp_path / "o.xlsx"
    clean(f, out)
    wb = zipfile.ZipFile(out).read("xl/workbook.xml").decode()
    assert 'name="Editor 1 - Personal View"' in wb and 'name="Print layout"' in wb
