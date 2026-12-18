import io
import json
import zipfile

from docx_sanitizer.cli import main
from docx_sanitizer.web import create_app

from .test_core import make_docx, p, r


def test_web_single_and_multi():
    client = create_app().test_client()
    assert b"DOCX Sanitizer" in client.get("/").data
    data = make_docx(p(r("a  b")))
    res = client.post("/api/clean", data={"files": (io.BytesIO(data), "My doc.docx"), "options": json.dumps({"quotes": "angular"})})
    assert res.status_code == 200
    assert "My doc_clean.docx" in res.headers["Content-Disposition"]
    report = json.loads(res.headers["X-Sanitizer-Report"])
    assert report["My doc.docx"]["multiple spaces collapsed"] == 1
    res = client.post("/api/clean", data={"files": [(io.BytesIO(data), "a.docx"), (io.BytesIO(data), "b.docx")]})
    assert sorted(zipfile.ZipFile(io.BytesIO(res.data)).namelist()) == ["a_clean.docx", "b_clean.docx"]


def test_web_errors():
    client = create_app().test_client()
    assert client.post("/api/clean", data={}).status_code == 400
    res = client.post("/api/clean", data={"files": (io.BytesIO(b"x"), "a.doc")})
    assert res.status_code == 400 and "docx" in res.json["error"]
    res = client.post("/api/clean", data={"files": (io.BytesIO(make_docx()), "a.docx"), "options": json.dumps({"quotes": "nope"})})
    assert res.status_code == 400


def test_cli_folder(tmp_path):
    (tmp_path / "in").mkdir()
    (tmp_path / "in" / "one.docx").write_bytes(make_docx(p(r("x"))))
    assert main([str(tmp_path / "in"), "-o", str(tmp_path / "out"), "--quotes=off", "-q"]) == 0
    assert (tmp_path / "out" / "one_clean.docx").exists()


def test_browser_entry_point(tmp_path):
    from docx_sanitizer.browser import clean_paths

    src = tmp_path / "in.docx"
    src.write_bytes(make_docx(p(r("a  b"))))
    out = tmp_path / "out.bin"
    result = json.loads(clean_paths([str(src)], ["Book.docx"], "{}", str(out)))
    assert result["name"] == "Book_clean.docx"
    assert result["reports"]["Book.docx"]["multiple spaces collapsed"] == 1
    result = json.loads(clean_paths([str(src), str(src)], ["a.docx", "b.docx"], "{}", str(out)))
    assert result["name"] == "clean_docx.zip"
    assert zipfile.ZipFile(out).namelist() == ["a_clean.docx", "b_clean.docx"]
    bad = tmp_path / "bad.docx"
    bad.write_bytes(b"nope")
    assert "error" in json.loads(clean_paths([str(bad)], ["bad.docx"], "{}", str(out)))


def test_static_site_build(tmp_path):
    import importlib.util
    from pathlib import Path

    spec = importlib.util.spec_from_file_location("site_build", Path(__file__).parent.parent / "site" / "build.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    out = mod.build(tmp_path / "site")
    html = (out / "index.html").read_text()
    assert "pyodide.js" in html and "api/clean" not in html
    assert (out / "py" / "docx_sanitizer" / "core.py").exists()


def test_browser_duplicate_names(tmp_path):
    import json
    import zipfile

    from docx_sanitizer.browser import clean_paths

    src = tmp_path / "a.docx"
    src.write_bytes(make_docx(p(r("Hi"))))
    out = tmp_path / "out.zip"
    result = json.loads(clean_paths([str(src), str(src)], ["ch.docx", "ch.docx"], "{}", str(out)))
    assert set(result["reports"]) == {"ch.docx", "ch (2).docx"}
    assert zipfile.ZipFile(out).namelist() == ["ch_clean.docx", "ch_clean (2).docx"]


def test_site_build_refuses_foreign_dir(tmp_path):
    import importlib.util
    from pathlib import Path

    import pytest

    spec = importlib.util.spec_from_file_location("site_build", Path(__file__).parent.parent / "site" / "build.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    (tmp_path / "keep.txt").write_text("x")
    with pytest.raises(SystemExit):
        mod.build(tmp_path)
    assert (tmp_path / "keep.txt").exists()
    mod.build(tmp_path / "site")
    mod.build(tmp_path / "site")


def test_spanish_translations_cover_ui_and_report():
    import re
    from pathlib import Path

    from docx_sanitizer.i18n import ES
    from docx_sanitizer.web import option_groups

    texts = set()
    for group, items in option_groups().items():
        texts.add(group)
        for o in items:
            texts.update(filter(None, [o["label"], o["help"], *(o["choices"] or {}).values()]))
    src = (Path(__file__).parent.parent / "docx_sanitizer" / "core.py").read_text()
    texts.update(re.findall(r'r\.add\("([^"]+)"', src))
    texts.update(re.findall(r'sub\(.*, "([^"]+)"\)$', src, re.M))
    texts.update(re.findall(r'raise ValueError\("([^"]+)"', src))
    html = (Path(__file__).parent.parent / "docx_sanitizer" / "templates" / "index.html").read_text()
    texts.update(t.replace("&amp;", "&") for t in re.findall(r"data-i18n>([^<{]+)<", html))
    texts.update(re.findall(r'\bt\("([^"]+)"', html))
    missing = sorted(t for t in texts if t not in ES)
    assert not missing, missing


def test_pages_embed_translations():
    app = create_app()
    html = app.test_client().get("/").get_data(as_text=True)
    assert "Español" in html and "Limpiar y descargar" in html
