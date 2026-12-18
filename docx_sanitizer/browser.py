"""Entry point used by the in-browser (Pyodide) version: files are exchanged through the virtual filesystem."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import PurePath

from .core import Options, sanitize_bytes


def clean_name(filename: str) -> str:
    return f"{PurePath(filename or 'document.docx').stem}_clean.docx"


def unique_name(name: str, taken) -> str:
    stem, suffix = PurePath(name).stem, PurePath(name).suffix
    candidate, n = name, 2
    while candidate in taken:
        candidate, n = f"{stem} ({n}){suffix}", n + 1
    return candidate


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
        out_name = unique_name(clean_name(name), {n for n, _ in results})
        results.append((out_name, data))
        reports[unique_name(name, reports)] = report.as_dict()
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
