"""Make examples/quarterly-report.xlsx: a small workbook with made-up identifying metadata.

Needs openpyxl (not a dependency of xlsx-scrub; this script is not run in CI).
"""
import datetime as dt
import re
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment

out = Path(__file__).with_name("quarterly-report.xlsx")
tmp = out.with_suffix(".tmp.xlsx")
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Sales"
ws.append(["Region", "Q1", "Q2", "Total"])
for i, (r, a, b) in enumerate([("North", 120, 135), ("South", 98, 110), ("East", 143, 150)], 2):
    ws.append([r, a, b, f"=B{i}+C{i}"])
ws["B2"].comment = Comment("check with finance", "Dana Example")
hidden = wb.create_sheet("Notes")
hidden.sheet_state = "hidden"
hidden["A1"] = "scratch"
wb.properties.creator = "Dana Example"
wb.properties.lastModifiedBy = "Lee Sample"
wb.properties.title = "Quarterly report"
wb.properties.created = wb.properties.modified = dt.datetime(2026, 11, 2, 9, 30)
wb.save(tmp)

with zipfile.ZipFile(tmp) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
    names = zin.namelist()
    for n in names:
        data = zin.read(n)
        if n == "xl/workbook.xml":
            t = data.decode()
            t = t.replace("<workbook ", '<workbook xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac" mc:Ignorable="x15ac" ', 1)
            t = re.sub(r"(<workbookPr[^>]*/>)", r'\1<mc:AlternateContent><mc:Choice Requires="x15"><x15ac:absPath url="C:\\Users\\dana\\Documents\\Reports\\" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"/></mc:Choice></mc:AlternateContent>', t, count=1)
            data = t.encode()
        elif n == "docProps/app.xml":
            data = data.decode().replace("</Properties>", "<Company>Example Corp</Company><Manager>Pat Boss</Manager></Properties>").encode()
        elif n == "_rels/.rels":
            data = data.decode().replace("</Relationships>", '<Relationship Id="rIdT" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail" Target="docProps/thumbnail.jpeg"/></Relationships>').encode()
        elif n == "[Content_Types].xml":
            t = data.decode()
            if 'Extension="jpeg"' not in t:
                t = t.replace("<Default ", '<Default Extension="jpeg" ContentType="image/jpeg"/><Default ', 1)
            data = t.encode()
        zout.writestr(n, data)
    zout.writestr("docProps/thumbnail.jpeg", b"\xff\xd8\xff\xe0 made-up thumbnail \xff\xd9")
tmp.unlink()
print("wrote", out)
