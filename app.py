"""Локальный веб-интерфейс. Запуск: python app.py"""
import json
import os
import re
import threading
import webbrowser
import zipfile
from urllib.parse import quote

from flask import Flask, Response, abort, jsonify, request, send_from_directory

from blankomat import custom, settings
from blankomat.extract import ExtractError, extract, find_tesseract
from blankomat.fields import COMPANIES, LEASE_INPUTS, TYPES, template_fields
from blankomat.fill import (FAMILIES, LEASE_FIELDS, PLACEMENTS, SIGNERS, UNPLACED, FillError, fill,
                            find_template)
from blankomat.parse import check, merge

PORT = int(os.environ.get("BLANKOMAT_PORT", 8765))
app = Flask(__name__, static_folder=None)
app.config["MAX_CONTENT_LENGTH"] = 60 * 1024 * 1024
app.json.sort_keys = False  # порядок полей в форме как в fields.py


@app.before_request
def only_this_computer():
    # Чужой сайт, открытый в том же браузере, не должен обращаться к программе.
    if request.host not in (f"127.0.0.1:{PORT}", f"localhost:{PORT}"):
        abort(403)
    if request.method not in ("GET", "HEAD") and request.headers.get("X-Requested-With") != "blankomat":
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


@app.errorhandler(FillError)
def fill_error(e):
    return jsonify(error=str(e)), 400


def template_text(path):
    with zipfile.ZipFile(path) as z:
        return z.read("word/document.xml").decode("utf-8")


# поле формы может попадать в шаблон только производной от него фразой
DERIVED = {"vat": ["vat", "vat_included", "vat_phrase", "vat_paid", "vat_part"],
           "fee_basis": ["fee_basis_phrase"], "premises_act": ["fee_basis_phrase"],
           "premises_act_date": ["fee_basis_phrase"],
           "price_change": ["price_change", "territory_action"]}


def builtin_documents(kind, family):
    """Встроенные документы, для которых на этом компьютере есть шаблоны."""
    result = {}
    for document, (label, _) in FAMILIES[family][1].items():
        lease = family != "placement"
        places = list(PLACEMENTS) if document == "contract" and family not in UNPLACED else [None]
        paths = {(s, p): find_template(document, kind, s, family, p) for s in SIGNERS for p in places}
        found = [choice for choice, path in paths.items() if path]
        if not found:
            continue
        # спрашиваем только то, что есть в шаблонах: у физлиц, например, нет выбора «с НДС»
        # (конвертер кладёт каждое поле в один фрагмент, поэтому хватает поиска по тексту)
        used = "".join(template_text(paths[choice]) for choice in found) if lease else ""
        # у приложений «нам платять» подписант не выбирается
        signers = {s: n for s, n in SIGNERS.items() if any(s == f for f, _ in found)}
        if "edo" in signers:
            signers["director"] = "директор (на папері)"
        result[document] = {
            "label": label,
            "signers": signers if family != "other" and (lease or document == "contract") else {},
            "placements": {p: n for p, n in PLACEMENTS.items() if any(p == f for _, f in found)},
            "fields": {k: LEASE_INPUTS[k] for k in LEASE_FIELDS.get(document, [])
                       if any("{{%s}}" % name in used for name in DERIVED.get(k, [k]))},
            "table": "for r in rows" in used,
        }
    return result


@app.get("/api/types")
def types():
    result = {}
    for kind, t in TYPES.items():
        families = {family: {"label": label, "documents": builtin_documents(kind, family)}
                    for family, (label, _) in FAMILIES.items()}
        result[kind] = {**t, "template_fields": template_fields(kind),
                        "families": {k: f for k, f in families.items() if f["documents"]}}
    return jsonify(types=result)


@app.get("/api/templates")
def get_templates():
    return jsonify(custom.listing())


@app.post("/api/templates/inspect")
def inspect_template():
    return jsonify(custom.inspect(request.files["file"].read()))


@app.post("/api/templates")
def post_template():
    form = request.form
    template_id = custom.save(request.files["file"].read(), form["name"], form["type"],
                              json.loads(form["mapping"]))
    return jsonify(id=template_id)


@app.delete("/api/templates/<template_id>")
def delete_template(template_id):
    custom.delete(template_id)
    return "", 204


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
            if method == "empty":
                files.append({"name": upload.filename, "method": method})
                continue
            documents.append((upload.filename, method, text))
            files.append({"name": upload.filename, "method": method, "text": text})
        except ExtractError as e:
            files.append({"name": upload.filename, "error": str(e)})
    kind = request.form.get("type", "fop")
    if kind not in TYPES:
        abort(400)
    fields = merge(documents, kind)
    for key, warning in check({k: f["value"] for k, f in fields.items()}).items():
        fields[key]["warnings"].append(warning)
    return jsonify(files=files, fields=fields)


@app.post("/api/generate")
def api_generate():
    values = request.get_json()
    template_id, prefix = values.get("template"), "Договір"
    meta = {"type": values.get("type") or "fop"}
    if template_id:
        template, meta = custom.load(template_id)
        data = custom.render(template, meta["mapping"], values)
    else:
        data = fill(values)
        prefix = FAMILIES[values.get("family") or "placement"][1][values.get("document") or "contract"][1]
    who = (values.get("kp_short_name") or values.get("kp_name") or "КА").strip()
    if meta["type"] not in COMPANIES:
        who = who.split()[0]  # у людей в имени файла только фамилия
    name = f"{prefix}_{values.get('contract_number') or 'без номера'}_{who[:60]}.docx"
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
