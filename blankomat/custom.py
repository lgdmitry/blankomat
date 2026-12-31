"""Свои шаблоны: пропуски, выделенные в Word жёлтым, и что в них подставлять.

Jinja здесь не используется: текст из чужого файла не должен выполняться.
Шаблон хранится как есть, рядом лежит JSON с назначением пропусков.
"""
import io
import json
import re
import uuid
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.text.run import Run

from .fields import TYPES, template_fields
from .fill import FillError, long_date
from .parse import short_name

FOLDER = Path(__file__).resolve().parent.parent / "templates_user"
MAX_UNPACKED = 100 * 1024 * 1024
BLANK = "______________"


def open_document(data):
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            if sum(i.file_size for i in z.infolist()) > MAX_UNPACKED:
                raise FillError("Файл слишком большой")
        return Document(io.BytesIO(data))
    except FillError:
        raise
    except Exception:
        raise FillError("Не получилось открыть: нужен документ Word (.docx)")


def roots(doc):
    yield doc.element.body
    for s in doc.sections:
        for part in (s.header, s.first_page_header, s.even_page_header,
                     s.footer, s.first_page_footer, s.even_page_footer):
            if not part.is_linked_to_previous:
                yield part._element


def highlighted(r):
    rpr = r.find(qn("w:rPr"))
    if rpr is None:
        return False
    mark, shade = rpr.find(qn("w:highlight")), rpr.find(qn("w:shd"))
    return (mark is not None and mark.get(qn("w:val")) != "none") or (
        shade is not None and shade.get(qn("w:fill")) == "FFFF00")


def find_blanks(doc):
    """-> (текст до, выделенные фрагменты, текст после) по порядку в документе."""
    for root in roots(doc):
        previous = ""
        for p in root.iter(qn("w:p")):
            runs = [Run(r, None) for r in p.iter(qn("w:r")) if next(r.iterancestors(qn("w:p"))) is p]
            texts = [run.text for run in runs]
            start = None
            for i, run in enumerate(runs + [None]):
                if run is not None and highlighted(run._r):
                    start = i if start is None else start
                    continue
                if start is not None and "".join(texts[start:i]).strip():
                    before = f"{previous} {''.join(texts[:start])}"
                    yield before[-80:].lstrip(), runs[start:i], "".join(texts[i:])[:50]
                start = None
            previous = "".join(texts) if "".join(texts).strip() else previous


def inspect(data):
    blanks = [{"before": before, "text": "".join(r.text for r in runs), "after": after}
              for before, runs, after in find_blanks(open_document(data))]
    if not blanks:
        raise FillError("В шаблоне нет жёлтых пропусков. Выделите в Word жёлтым маркером "
                        "всё, что меняется от договора к договору.")
    return blanks


def value_for(rule, values):
    if rule["kind"] == "text":
        return rule["text"]
    if rule["kind"] == "manual":
        return str(values.get("manual", {}).get(rule["label"], "")).strip() or BLANK
    key = rule["key"]
    if key == "contract_date":
        return long_date(values.get(key))
    if key == "kp_short":
        name = str(values.get("kp_name", "")).strip()
        return short_name(name) if name else BLANK
    return str(values.get(key, "")).strip() or BLANK


def render(data, mapping, values):
    doc = open_document(data)
    blanks = list(find_blanks(doc))
    if len(blanks) != len(mapping):
        raise FillError("Шаблон не совпадает с настройками, добавьте его заново")
    for (_, runs, _), rule in zip(blanks, mapping):
        if rule["kind"] == "keep":
            continue
        text = re.sub(r"[\x00-\x08\x0b-\x1f]", "", value_for(rule, values))
        placed = False
        for run in runs:
            if run.text:  # пустые фрагменты могут нести картинки, их не трогаем
                run.text = "" if placed else text
                placed = True
            for tag in ("w:highlight", "w:shd"):
                for el in run._r.findall(f"{qn('w:rPr')}/{qn(tag)}"):
                    el.getparent().remove(el)
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def clean_rule(rule, allowed):
    kind = rule.get("kind") if isinstance(rule, dict) else None
    if kind == "keep":
        return {"kind": kind}
    if kind == "field" and rule.get("key") in allowed:
        return {"kind": kind, "key": rule["key"]}
    if kind == "text" and str(rule.get("text", "")).strip():
        return {"kind": kind, "text": str(rule["text"]).strip()}
    if kind == "manual" and str(rule.get("label", "")).strip():
        return {"kind": kind, "label": str(rule["label"]).strip()}
    raise FillError("Для каждого пропуска выберите, что в него подставлять, и заполните название или текст")


def paths(template_id):
    if not re.fullmatch(r"[0-9a-f]{32}", str(template_id)):
        raise FillError("Шаблон не найден")
    return FOLDER / f"{template_id}.docx", FOLDER / f"{template_id}.json"


def save(data, name, kind, mapping):
    name = str(name).strip()
    if not name:
        raise FillError("Впишите название шаблона")
    if kind not in TYPES:
        raise FillError("Неизвестный тип контрагента")
    if len(mapping) != len(inspect(data)):
        raise FillError("Назначены не все пропуски")
    rules = [clean_rule(rule, template_fields(kind)) for rule in mapping]
    template_id = uuid.uuid4().hex
    docx, meta = paths(template_id)
    FOLDER.mkdir(exist_ok=True)
    docx.write_bytes(data)
    meta.write_text(json.dumps({"name": name, "type": kind, "mapping": rules}, ensure_ascii=False, indent=2),
                    encoding="utf-8")
    return template_id


def listing():
    found = [{"id": p.stem, **json.loads(p.read_text(encoding="utf-8"))} for p in FOLDER.glob("*.json")]
    return sorted(found, key=lambda t: t["name"].lower())


def load(template_id):
    docx, meta = paths(template_id)
    try:
        return docx.read_bytes(), json.loads(meta.read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise FillError("Шаблон не найден")


def delete(template_id):
    for path in paths(template_id):
        path.unlink(missing_ok=True)
