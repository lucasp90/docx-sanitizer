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
