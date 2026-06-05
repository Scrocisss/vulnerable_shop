from __future__ import annotations

import json
from collections import defaultdict
from pathlib import Path

from flask import Flask, abort, render_template, send_from_directory


BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "app" / "data" / "site_content.json"
DOCS_DIR = BASE_DIR / "storage" / "documents"


app = Flask(__name__, template_folder="app/templates", static_folder="app/static")
app.config["TEMPLATES_AUTO_RELOAD"] = True
app.jinja_env.auto_reload = True
_content_cache: dict | None = None
_content_mtime: float | None = None


def format_size(num_bytes: int) -> str:
    if num_bytes >= 1024 * 1024:
        return f"{num_bytes / (1024 * 1024):.1f} MB"
    return f"{round(num_bytes / 1024)} kB"


def load_content() -> dict:
    global _content_cache, _content_mtime

    current_mtime = DATA_FILE.stat().st_mtime
    if _content_cache is not None and _content_mtime == current_mtime:
        return _content_cache

    with DATA_FILE.open("r", encoding="utf-8") as handle:
        data = json.load(handle)

    documents_by_page: dict[str, list[dict]] = defaultdict(list)
    for document in data["documents"]:
        file_path = DOCS_DIR / document["filename"]
        if file_path.exists():
            document["size_label"] = format_size(file_path.stat().st_size)
        documents_by_page[document["page"]].append(document)

    data["documents_by_page"] = documents_by_page
    data["documents_by_id"] = {document["id"]: document for document in data["documents"]}
    _content_cache = data
    _content_mtime = current_mtime
    return data


@app.context_processor
def inject_globals() -> dict:
    content = load_content()
    return {
        "company": content["company"],
        "navigation": content["navigation"],
        "footer": content["footer"],
    }


@app.route("/")
def home() -> str:
    content = load_content()
    featured_ids = content["pages"]["home"]["featured_documents"]
    featured_documents = [content["documents_by_id"][item] for item in featured_ids]
    return render_template(
        "home.html",
        page=content["pages"]["home"],
        metrics=content["metrics"],
        sectors=content["sectors"],
        featured_documents=featured_documents,
        team=content["team"],
    )


@app.route("/services")
def services() -> str:
    content = load_content()
    page = content["pages"]["services"]
    return render_template(
        "services.html",
        page=page,
        services=content["services"],
        documents=content["documents_by_page"]["services"],
    )


@app.route("/intelligence")
def intelligence() -> str:
    content = load_content()
    page = content["pages"]["intelligence"]
    return render_template(
        "intelligence.html",
        page=page,
        intelligence_tracks=content["intelligence_tracks"],
        documents=content["documents_by_page"]["intelligence"],
    )


@app.route("/library")
def library() -> str:
    content = load_content()
    page = content["pages"]["library"]
    return render_template(
        "library.html",
        page=page,
        documents=content["documents"],
    )


@app.route("/documents/<path:filename>")
def documents(filename: str):
    file_path = DOCS_DIR / filename
    if not file_path.exists():
        abort(404)
    return send_from_directory(DOCS_DIR, filename, as_attachment=False)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8080, debug=True)
