"""Шаблоны безоплатного сервитута: прочерки и подсказки превращаются в {{поля}}.

КА «Власник» (ОСББ или юрлицо), мы «Користувач». Акты и соглашение о прекращении в оригиналах написаны
под ОСББ, но всё, что относится к КА, подставляется, поэтому они служат и для юрлиц.
Вызывается из prepare_templates.py, что куда подставляется: docs/servitude.md.
"""
import re

from docx import Document
from docx.oxml.ns import qn

from tools.prepare_lease import DATE, SIGNATURE_LINE, apply, clear_red, unfilled
from tools.prepare_service import ANY_DATE, COMPANY, their_cells
from tools.prepare_template import loop_row, strip_links, text_of
from tools.prepare_templates import put, remove_yellow, right_align, round_sizes, set_text

RULES = [
    # КА
    (r"((?:Об.єднання співвласників багатоквартирного будинку|Товариство з обмеженою відповідальністю)"
     r"\s*[“«\"]_+[”»\"])", "{{kp_name}}"),
    (r"в особі +((?:Голови [Пп]равління|Директора)\s*_+)", "{{kp_signer_genitive}}"),
    (r"на підставі +(_+)", "{{kp_signer_basis}}"),
    (r"речових прав\s*№\s*(_+)\s*від\s*([_.]+?)\s*р\.", "{{property_number}}", "{{property_date}}"),
    (r"(Вказати ел\. пошту.*?видалити)", "{{kp_email}}"),
    # номера и даты
    (r"^\s*ДОГОВІР №\s*(_+)", "{{contract_number}}"),
    (r"^\s*Додаткова угода\s*№\s*(_+)", "{{doc_number}}"),
    (r"сервітуту\s+від\s*(%s)\s*р\.\s*№\s*(_+)" % ANY_DATE, "{{contract_date}}", "{{contract_number}}"),
    (r"(?:[Дд]оговору|[Дд]оговір)[^№_{]{0,100}№\s*(_+)", "{{contract_number}}"),
    (r"сервітуту\s+№\s*(_+)\s*від", "{{contract_number}}"),  # номер с новой строки
    (r"^\s*№\s*(_+)\s*від", "{{contract_number}}"),
    (r"\{\{contract_number\}\}\s*від\s*(%s)" % ANY_DATE, "{{contract_date}}"),
    (r"^\s*(м\.\s*Київ)", "{{city_top}}"),
    (r"^\s*(м\.\s*_+)", "{{city_full}}"),
    # прекращение и площадь
    (r"з\s*(%s) року припинити" % DATE, "{{end_date}}"),
    (r"строку дії Договору є\s*(%s)" % DATE, "{{last_day}}"),
    (r"площею\s*(_+)\s*кв\.м", "{{total_area}}"),
]

# реквизиты КА
LINES = [
    (r"^\s*((?:ОСББ|ТОВ)\s*«_+»)\s*$", "{{kp_short_name}}"),
    (r"^\s*(_+\s*,\s*м\.\s*_+\s*,\s*вул\.\s*_+\s*,\s*буд\.\s*_+)", "{{kp_address}}"),
    (r"ЄДРПОУ:?(\s*_+)", " {{kp_edrpou}}"),
    (r"[Рр]/р:?\s*((?:UA ?)?_+)", "{{kp_iban}}"),
    (r"(?:контактний телефон:|[Тт]ел\.)\s*(_+)", "{{kp_phone}}"),
    (r"e-?mail\s*:\s*(_+)", "{{kp_email}}"),
    (r"Відповідальний\s+менеджер(\s*_[_ ]*)\s*$", " {{manager_name}} {{manager_phone}}"),
]

# линия с фамилией нашего директора остаётся как есть
OUR_SIGNATURE = re.compile(r"_\s*/?\s*[А-ЯІЇЄ][а-яіїє']+ [А-ЯІЇЄ']{3,}\s*/?\s*$")

# ячейки строки таблицы мест
TABLES = {
    "act_start": ["{{r.n}}", "{{r.place}}{% if r.area %}, площа Місця – {{r.area}} кв.м.{% endif %}",
                  "{{r.config}}", "{{r.spot}}"],
    "act_end": ["{{r.n}}", "{{r.place}}{% if r.area %}, площа {{r.area_text}} м2{% endif %}",
                "{{r.state or 'Без пошкоджень. У доброму стані.'}}"],
}


def places_table(doc, texts):
    for table in doc.element.body.iter(qn("w:tbl")):
        rows = table.findall(qn("w:tr"))
        if text_of(rows[0]).startswith("№ п/п"):
            loop_row(table, rows[1], texts)
            return True
    return False


def prepare_servitude(src, dst, name):
    """-> (найденные в шаблоне наши реквизиты, прочерки без правила)."""
    doc = Document(src)
    document = re.match(r"servitude_(\w+?)_(?:osbb|tov)_", name).group(1)
    date_field = "{{contract_date}}" if document == "contract" else "{{act_date}}"
    found, left = {}, []
    strip_links(doc)
    round_sizes(doc)
    theirs = their_cells(doc)
    for p in list(doc.element.body.iter(qn("w:p"))):
        original = text_of(p).strip()
        if not original:
            continue
        for pattern, key in COMPANY:
            match = re.search(pattern, text_of(p))
            if match:
                found[key] = match.group(1).strip()
                put(p, pattern, "{{%s}}" % key)
        apply(p, RULES)
        apply(p, LINES)
        if next(p.iterancestors(qn("w:tc")), None) in theirs:
            if original in ("Голова правління", "Голова Правління", "Директор"):
                set_text(p, "{{kp_signer_position}}")
            elif re.fullmatch(r"_+\s*/[_. ]+/", original):
                set_text(p, SIGNATURE_LINE.replace("{{kp_short}}", "/{{kp_short}}/"))
        apply(p, [(r"(%s)" % DATE, date_field)])
        # дата без пробела перед «р.» и «року»
        for field in ("contract_date", "act_date", "end_date", "last_day", "property_date"):
            put(p, r"\{\{%s(\}\})(?=р)" % field, "}} ")
        put(p, r"\{\{contract_number(\}\})(?=від)", "}} ")
        clear_red(p)
        right_align(doc, p)
        if unfilled(p) and not OUR_SIGNATURE.search(text_of(p)) and "{{kp_short}}" not in text_of(p):
            left.append((p, text_of(p).strip()))

    if document in TABLES and not places_table(doc, TABLES[document]):
        raise ValueError(f"{src}: не найдена таблица мест размещения")
    remaining = set(doc.element.body.iter(qn("w:p")))
    left = [text for p, text in left if p in remaining and unfilled(p) and "{%" not in text_of(p)]
    remove_yellow(doc)
    doc.save(dst)
    return found, left
