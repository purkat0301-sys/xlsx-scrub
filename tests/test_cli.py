from make import build
from xlsx_scrub.cli import main
import zipfile


def test_scan_exit_codes(tmp_path, capsys):
    f = build(tmp_path / "a.xlsx")
    assert main(["scan", str(f)]) == 1
    out = capsys.readouterr().out
    assert "dc:creator = 'Dana Example'" in out and "(reported only)" in out
    assert main(["scan", str(f), "--redact"]) == 1
    assert "Dana Example" not in capsys.readouterr().out
    clean_file = tmp_path / "c.xlsx"
    assert main(["clean", str(f), str(clean_file)]) == 0
    assert main(["scan", str(clean_file)]) == 0  # only report-only items remain
    (tmp_path / "bad.xlsx").write_bytes(b"x")
    assert main(["scan", str(tmp_path / "bad.xlsx")]) == 2


def test_clean_needs_a_target(tmp_path, capsys):
    f = build(tmp_path / "a.xlsx")
    assert main(["clean", str(f)]) == 2
    assert main(["clean", str(f), str(f)]) == 2
    assert "use --in-place" in capsys.readouterr().err
    assert "Dana" in zipfile.ZipFile(f).read("docProps/core.xml").decode()


def test_in_place(tmp_path, capsys):
    f = build(tmp_path / "a.xlsx")
    assert main(["clean", str(f), "--in-place", "--text"]) == 0
    z = zipfile.ZipFile(f)
    assert "Dana" not in z.read("docProps/core.xml").decode() and "Q3" not in z.read("docProps/core.xml").decode()
