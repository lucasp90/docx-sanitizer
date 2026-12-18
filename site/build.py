"""Build the static, in-browser version of the web UI into _site/ (deployed to GitHub Pages).

    python site/build.py [--out _site]
"""

from __future__ import annotations

import argparse
import hashlib
import shutil
import sys
from pathlib import Path

from jinja2 import Environment, FileSystemLoader, select_autoescape

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from docx_sanitizer.i18n import ES  # noqa: E402
from docx_sanitizer.web import option_groups  # noqa: E402

PYODIDE_VERSION = "v0.27.7"
PY_FILES = ["__init__.py", "core.py", "browser.py"]


def build(out: Path) -> Path:
    pkg = ROOT / "docx_sanitizer"
    if out.exists():
        if any(out.iterdir()) and not (out / ".nojekyll").exists():
            raise SystemExit(f"{out} is not empty and is not a previous site build; refusing to delete it")
        shutil.rmtree(out)
    (out / "py" / "docx_sanitizer").mkdir(parents=True)
    digest = hashlib.sha256()
    for name in PY_FILES:
        data = (pkg / name).read_bytes()
        digest.update(data)
        (out / "py" / "docx_sanitizer" / name).write_bytes(data)
    env = Environment(loader=FileSystemLoader(pkg / "templates"), autoescape=select_autoescape(["html"]))
    html = env.get_template("index.html").render(
        groups=option_groups(), static=True, es=ES, pyodide_version=PYODIDE_VERSION, build_id=digest.hexdigest()[:12],
    )
    (out / "index.html").write_text(html, encoding="utf-8")
    (out / ".nojekyll").write_text("")
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", type=Path, default=ROOT / "_site")
    print(build(ap.parse_args().out))
