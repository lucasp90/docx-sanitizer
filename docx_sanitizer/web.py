"""Small drag-and-drop web UI around the sanitizer."""

from __future__ import annotations

import argparse
import io
import json
import zipfile
from dataclasses import fields
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file

from .core import Options, sanitize_bytes

MAX_UPLOAD_MB = 100
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def option_groups() -> dict:
    defaults = Options()
    groups: dict[str, list] = {}
    for f in fields(Options):
        meta = f.metadata
        groups.setdefault(meta["group"], []).append({
            "name": f.name,
            "label": meta["label"],
            "help": meta.get("help", ""),
            "choices": meta.get("choices"),
            "default": getattr(defaults, f.name),
        })
    return groups


def clean_name(filename: str) -> str:
    stem = Path(filename or "document.docx").stem
    return f"{stem}_clean.docx"


def create_app() -> Flask:
    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024

    @app.get("/")
    def index():
        return render_template("index.html", groups=option_groups(), max_mb=MAX_UPLOAD_MB)

    @app.post("/api/clean")
    def clean():
        uploads = [f for f in request.files.getlist("files") if f and f.filename]
        if not uploads:
            return jsonify(error="Upload at least one .docx file"), 400
        try:
            options = Options.from_mapping(json.loads(request.form.get("options") or "{}"))
        except (ValueError, TypeError) as exc:
            return jsonify(error=str(exc)), 400

        results, reports = [], {}
        for up in uploads:
            if not up.filename.lower().endswith(".docx"):
                return jsonify(error=f"{up.filename}: only .docx files are supported (save .doc files as .docx first)"), 400
            try:
                data, report = sanitize_bytes(up.read(), options)
            except ValueError as exc:
                return jsonify(error=f"{up.filename}: {exc}"), 400
            name = clean_name(up.filename)
            results.append((name, data))
            reports[up.filename] = report.as_dict()

        if len(results) == 1:
            name, data = results[0]
            resp = send_file(io.BytesIO(data), mimetype=DOCX_MIME, as_attachment=True, download_name=name)
        else:
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
                for name, data in results:
                    z.writestr(name, data)
            buf.seek(0)
            resp = send_file(buf, mimetype="application/zip", as_attachment=True, download_name="clean_docx.zip")
        resp.headers["X-Sanitizer-Report"] = json.dumps(reports, ensure_ascii=True)
        resp.headers["Access-Control-Expose-Headers"] = "X-Sanitizer-Report, Content-Disposition"
        return resp

    @app.errorhandler(413)
    def too_large(_):
        return jsonify(error=f"Upload too large (max {MAX_UPLOAD_MB} MB)"), 413

    return app


def main(argv=None) -> None:
    ap = argparse.ArgumentParser(prog="docx-sanitize-web")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=5000)
    args = ap.parse_args(argv)
    create_app().run(host=args.host, port=args.port)


if __name__ == "__main__":
    main()
