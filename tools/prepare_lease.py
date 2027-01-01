"""Шаблоны аренды: прочерки, красные подсказки и примеры в таблицах превращаются в {{поля}}.

Вызывается из prepare_templates.py. Что куда подставляется: docs/lease_fop.md.
"""
import re

from docx import Document
from docx.oxml.ns import qn

from tools.prepare_template import loop_row, strip_links, text_of
from tools.prepare_templates import put, right_align, set_text

# пустая дата: «__» ______ 202_ (встречается и с уже вписанным годом)
DATE = r"[«“]\s*_+\s*[»”]\s*_+\s*202[_\d]?"
HOLIDAY = r"_+ _+ 202_"

# Наши реквизиты: что вписано в шаблоне, берётся из настроек.
COMPANY = [
    (r"в особі директора ([^_{]+?), (?:який|що) діє", "company_director"),
    (r"^\s*(\d{5}, м\. [^_]+?)\s*$", "company_address"),
    (r"ЄДРПОУ:?\s*(\d{8})", "company_code"),
    (r"IBAN:?\s*(UA\d{27})", "company_iban"),
    (r"ІПН:?\s*(?:№\s*)?(\d{10,12})", "company_vat"),
    (r"e-?mail\s*:\s*([^\s_{]+@[^\s_{]+)", "company_email"),
    (r"тел\.:?\s*(\d[\d \-()]+\d)", "company_phone"),
]

# Действуют везде, в том числе в форме ежемесячного акта.
REFERENCES = [
    (r"(?:[Дд]оговору|[Дд]оговір|[Дд]оговором)[^№_{]{0,80}№\s*(_+)", "{{contract_number}}"),
    (r"^\s*№\s*(_+)\s*від", "{{contract_number}}"),
    (r"\{\{contract_number\}\}\s*від\s*(%s)" % DATE, "{{contract_date}}"),
    (r"Місце складання:\s*(_+)", "{{city}}"),
]

BODY = [
    (r"підприємець\s*(_+), РНОКПП\s*(_+)", "{{kp_name}}", "{{kp_code}}"),
    (r"дата реєстрації\s*(_+), номер реєстрації\s*(_+)", "{{kp_reg_date}}", "{{kp_reg_number}}"),
    (r"в особі представника\s*(_+(?: +_+)*),", "{{nb_rep}}"),
    (r"[Дд]овіреності\s*№\s*(_+)\s*від\s*([_.]+(?:202_*)?)", "{{nb_proxy_number}}", "{{nb_proxy_date}}"),
    (r"ДОГОВІР №\s*(_+)", "{{contract_number}}"),
    (r"ДОДАТКОВА УГОДА\s*№\s*(_+)", "{{doc_number}}"),
    (r"^\s*АКТ\s*№\s*(_+(?: +_+)*)", "{{doc_number}}"),
    (r"^\s*м\.(\s*_+)", " {{city}}"),
    (r"загальною площею\s*(_+)\s*кв", "{{total_area}}"),
    (r"з\s*(%s) року припинити" % DATE, "{{end_date}}"),
    (r"канікул з (%s) року по (%s)" % (HOLIDAY, HOLIDAY), "{{holiday_from}}", "{{holiday_to}}"),
    # красные подсказки
    (r"на підставі\s*(вказати підставу.*?видалити\.?)", "{{premises_basis}}."),
    (r"Орендодавець підтверджує, що (має статус .*?видалити[ .]*)$", "{{kp_tax_status}}."),
    (r"(Вказати ел\. пошту.*?видалити[ .]*)$", "{{kp_email}}."),
    (r"(змінити \(збільшити/зменшити.*?видалити\.\))", "{{price_change}}"),
    (r"\((з(?:і сплатою)? (?:ПДВ )?або без сплати ПДВ\..*?видалити\.)\)", "{{vat}}"),
    (r"складає (150 \(.*?коп\. без сплати або зі сплатою ПДВ.*?видалити\.\)?\.?)", "{{total}}, {{vat}}."),
    # акт с льготными месяцами: названия месяцев в оригинале вписаны словами
    (r"за\s+(__\s+вересень\s+202_р\.)", "{{grace_month_1}}"),
    (r"за\s+(__\s+жовтень\s+202_(?:\s+_+)?)", "{{grace_month_2}}"),
    (r"з\s+(__\s+листопада\s+202_р\._*)", "{{grace_month_3}}"),
    (r"розмір щомісячної орендної плати складає (150 \(.*?коп\.)", "{{total}}."),
]

# строки реквизитов арендодателя и подписи
LINES = [
    (r"^\s*ФОП\s*(_+)\s*$", "{{kp_name}}"),
    (r"^\s*«(_+)»\s*$", "{{kp_name}}"),
    (r"^\s*РНОКПП\s*(_+)", "{{kp_code}}"),
    (r"^\s*ЄДРПОУ\s*(_+)", " {{kp_code}}"),
    (r"^\s*(_+, (?:_+ обл\., )?м\. _+,\s*вул\.\s*_+, буд\. _+)", "{{kp_address}}"),
    (r"^\s*(_+, _+ обл\., м\. _+,)\s*$", "{{kp_address}}"),
    (r"^\s*IBAN:?\s*((?:UA)?\s*_+)", "{{kp_iban}}"),
    (r"^\s*р/р\s*((?:UA)?_+)", "{{kp_iban}}"),
    (r"^\s*в АТ «(_+)»", "{{kp_bank}}"),
    (r"^\s*в (_+)\s*$", "{{kp_bank}}"),
    (r"^\s*тел\. №\s*(_+)", "{{kp_accountant_phone}}"),
    (r"^\s*(?:Тел\./факс|тел\.):?\s*(_+)", "{{kp_phone}}"),
    (r"^\s*(?:email|e-mail):\s*(_+)", "{{kp_email}}"),
    (r"Відповідальний менеджер(\s*_[_ ]*)$", " {{manager_name}} {{manager_phone}}"),
    (r"^\s*Представник(\s*_[_ ]*\.?)\s*$", " ______________ {{manager_short}}"),
    (r"^\s*(_+\s+_+\._+\.?\s*_+|_+\s+_+)\s*$", "______________ {{kp_short}}"),
]

# форма акта в приложении к договору: вместо прочерков там слова
FORM_LINES = [
    ("Найменування Орендодавця", "Фізична особа – підприємець {{kp_name}}"),
    ("Адреса Орендодавця", "{{kp_address}}"),
    ("Код ЄДРПОУ Орендодавця", "РНОКПП {{kp_code}}"),
    ("Розрахунковий рахунок Орендодавця", "IBAN: {{kp_iban}}"),
    ("Телефон Орендодавця", "тел. {{kp_phone}}"),
    ("email Орендодавця", "e-mail: {{kp_email}}"),
    ("Електронна пошта Орендодавця", "e-mail: {{kp_email}}"),
    ("Посада, Підпис керівника Орендодавця", "______________ {{kp_short}}"),
]

# эти строки формы ежемесячного акта остаются пустыми
FORM_BLANKS = ("АКТ наданих послуг", "- представник", "___ грн.", "Загальний розмір орендної плати", "Сума ПДВ")

# акт при смерти КА это заполненный образец: всё вписанное заменяется полями
DEATH = [
    (r"^\s*АКТ №\s*(\d+)", "{{doc_number}}"),
    (r"^\s*м\. ([^_{«“\t]+?)\s*$", "{{city}}"),
    (r"^\s*([«“]\d\d[»”] \S+ \d{4})(?= ?р)", "{{act_date}}"),
    (r"приміщення № (\S+) від ([«“]\d+[»”] \S+ \d{4})", "{{contract_number}}", "{{contract_date}} "),
    (r"смерть Орендодавця \(?([^)]*?№\s*\d+)", "{{death_certificate}}"),
    (r"загальною площею (\d+) кв", "{{total_area}}"),
]

PLACE = "{{r.place}}{% if r.area %}, площа {{r.area}} м2{% endif %}"
ROW = ["{{r.n}}", PLACE, "{{r.config}}", "{{r.spot}}", "{{r.price}}{% if r.price %} грн.{% endif %}"]


def clear_red(p):
    """Поле, вставленное на место подсказки, не должно остаться красным."""
    for r in p.iter(qn("w:r")):
        color = r.find(f"{qn('w:rPr')}/{qn('w:color')}")
        if color is not None and color.get(qn("w:val"), "").upper() == "FF0000" \
                and "{{" in "".join(t.text or "" for t in r.iter(qn("w:t"))):
            color.getparent().remove(color)


def apply(p, rules):
    for pattern, *values in rules:
        for _ in range(3):  # в абзаце бывает две одинаковые ссылки
            if not put(p, pattern, *values):
                break


def premises_table(doc):
    for table in doc.element.body.iter(qn("w:tbl")):
        rows = table.findall(qn("w:tr"))
        if text_of(rows[0]).startswith("№ п/п"):
            texts = ROW[:len(rows[1].findall(qn("w:tc")))]
            loop_row(table, rows[1], texts)  # примеры ниже первой строки удаляются
            return True
    return False


def unfilled(p):
    """Прочерк, для которого нет правила. Линии подписей оставляются нарочно."""
    text = re.sub(r"\{\{.*?\}\}|\{%.*?%\}", "", text_of(p))
    signature = r"\s*(?:Директор|Представник)?[\s_.]*(?:[А-ЯІЇЄ][а-яіїє']+ [А-ЯІЇЄ']+)?\s*"
    return "_" in text and not re.fullmatch(signature, text)


def prepare_lease(src, dst, name):
    """-> (найденные в шаблоне наши реквизиты, прочерки без правила)."""
    doc = Document(src)
    document = name.removeprefix("lease_").split("_fop")[0]
    date_field = "{{contract_date}}" if document == "contract" else "{{act_date}}"
    found, left = {}, []
    strip_links(doc)

    form = witnesses = False
    previous = ""
    for p in list(doc.element.body.iter(qn("w:p"))):
        original = text_of(p).strip()
        if not original:
            continue
        for pattern, key in COMPANY:
            match = re.search(pattern, text_of(p))
            if match:
                found[key] = match.group(1).strip()
                put(p, pattern, "{{%s}}" % key)
        if "ФОРМА ЩОМІСЯЧНОГО" in original:
            form = True
        elif "КІНЕЦЬ ФОРМИ" in original:
            form = False

        if document == "act_death":
            apply(p, DEATH)
            if witnesses and "_" in original:
                # подписи людей компании: дальнейшие правила приняли бы линию за подпись ФОП
                set_text(p, "______________________ ______________________")
                continue
            witnesses = witnesses or "складено представниками" in original
        apply(p, REFERENCES)
        if form:
            for start, new in FORM_LINES:
                if original.startswith(start):
                    set_text(p, new)
        else:
            apply(p, BODY)
            if re.fullmatch(r"ПІП[\s_]+", original):
                who = "kp_accountant_name" if "бухгалтерського" in previous else "manager_name"
                put(p, r"^\s*ПІП\s*(_[_ ]*)", "{{%s}}" % who)
            elif re.fullmatch(r"_+", original):
                # голый прочерк в реквизитах: после названия идёт адрес, иначе это название
                put(p, r"(_+)", "{{kp_address}}" if previous.startswith("ФОП") else "{{kp_name}}")
            else:
                apply(p, LINES)
            apply(p, [(r"(%s)" % DATE, date_field)])
        # «30» грудня 2026р. -> с пробелом перед «р.» и «року»
        for field in ("contract_date", "act_date", "end_date", "nb_proxy_date", "holiday_from", "holiday_to"):
            put(p, r"\{\{%s(\}\})(?=р)" % field, "}} ")
        # в оригиналах прочерк бывает вплотную к соседнему слову
        put(p, r"РНОКПП(\{\{)", " {{")
        put(p, r"\{\{contract_number(\}\})(?=від)", "}} ")
        clear_red(p)
        right_align(doc, p)
        if unfilled(p) and not (form and original.startswith(FORM_BLANKS)):
            left.append(text_of(p).strip())
        previous = original

    # вторая строка адреса в акте возврата: весь адрес уже в первой
    for p in list(doc.element.body.iter(qn("w:p"))):
        if re.fullmatch(r"\s*вул\. _+, буд\. _+\s*", text_of(p)):
            p.getparent().remove(p)
            left = [line for line in left if line != text_of(p).strip()]

    if document in ("act_accept", "act_grace", "act_return", "act_death", "du_price") and not premises_table(doc):
        raise ValueError(f"{src}: не найдена таблица «№ п/п»")

    # адрес почты компании встречается и внутри текста
    if email := found.get("company_email"):
        for p in doc.element.body.iter(qn("w:p")):
            while put(p, "(%s)" % re.escape(email), "{{company_email}}"):
                pass

    doc.save(dst)
    return found, left
