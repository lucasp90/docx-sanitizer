"""Entry point used by the in-browser (Pyodide) version: files are exchanged through the virtual filesystem."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import PurePath

from .core import Options, sanitize_bytes


def clean_name(filename: str) -> str:
    return f"{PurePath(filename or 'document.docx').stem}_clean.docx"


def clean_paths(paths: list[str], names: list[str], options_json: str, out_path: str) -> str:
    """Clean ``paths`` (original file ``names``), write the result (.docx or .zip) to ``out_path``.

    Returns JSON: {"name": download name, "reports": {...}} or {"error": message}.
    """
    try:
        options = Options.from_mapping(json.loads(options_json or "{}"))
    except (ValueError, TypeError) as exc:
        return json.dumps({"error": str(exc)})
    results, reports = [], {}
    for path, name in zip(paths, names):
        try:
            with open(path, "rb") as fh:
                data, report = sanitize_bytes(fh.read(), options)
        except ValueError as exc:
            return json.dumps({"error": f"{name}: {exc}"})
        results.append((clean_name(name), data))
        reports[name] = report.as_dict()
    if len(results) == 1:
        download, payload = results[0]
    else:
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for n, data in results:
                z.writestr(n, data)
        download, payload = "clean_docx.zip", buf.getvalue()
    with open(out_path, "wb") as fh:
        fh.write(payload)
    return json.dumps({"name": download, "reports": reports})
