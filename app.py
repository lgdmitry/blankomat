"""Локальный веб-интерфейс. Запуск: python app.py"""
import os
import re
import threading
import webbrowser
from urllib.parse import quote

from flask import Flask, Response, abort, jsonify, request, send_from_directory

from blankomat import settings
from blankomat.extract import ExtractError, extract, find_tesseract
from blankomat.fill import FillError, fill
from blankomat.parse import check, merge

PORT = int(os.environ.get("BLANKOMAT_PORT", 8765))
app = Flask(__name__, static_folder=None)
app.config["MAX_CONTENT_LENGTH"] = 60 * 1024 * 1024


@app.before_request
def only_this_computer():
    # Чужой сайт, открытый в том же браузере, не должен обращаться к программе.
    if request.host not in (f"127.0.0.1:{PORT}", f"localhost:{PORT}"):
        abort(403)
    if request.method == "POST" and request.headers.get("X-Requested-With") != "blankomat":
        abort(403)


@app.get("/")
def index():
    return send_from_directory("web", "index.html")


@app.get("/favicon.ico")
def favicon():
    return "", 204


@app.get("/api/status")
def status():
    return jsonify(tesseract=bool(find_tesseract()))


@app.get("/api/settings")
def get_settings():
    return jsonify(settings.load())


@app.post("/api/settings")
def post_settings():
    settings.save(request.get_json())
    return "", 204


@app.post("/api/extract")
def api_extract():
    # Файлы обрабатываются в памяти и нигде не сохраняются.
    documents, files = [], []
    for upload in request.files.getlist("files"):
        try:
            text, method = extract(upload.filename, upload.read())
            documents.append((upload.filename, method, text))
            files.append({"name": upload.filename, "method": method, "text": text})
        except ExtractError as e:
            files.append({"name": upload.filename, "error": str(e)})
    fields = merge(documents)
    for key, warning in check({k: f["value"] for k, f in fields.items()}).items():
        fields[key]["warnings"].append(warning)
    return jsonify(files=files, fields=fields)


@app.post("/api/generate")
def api_generate():
    values = request.get_json()
    try:
        data = fill(values)
    except FillError as e:
        return jsonify(error=str(e)), 400
    surname = (values.get("kp_name") or "КА").split()[0]
    name = f"Договір_{values.get('contract_number') or 'без номера'}_{surname}.docx"
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "-", name)
    return Response(
        data,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"},
    )


if __name__ == "__main__":
    url = f"http://127.0.0.1:{PORT}/"
    print(f"Откройте в браузере: {url}\nЧтобы выйти, закройте это окно или нажмите Ctrl+C.")
    if not os.environ.get("BLANKOMAT_NO_BROWSER"):
        threading.Timer(1, webbrowser.open, [url]).start()
    app.run("127.0.0.1", PORT)
