"""Шаблоны участия в расходах дома (ОСББ, ЖБК): прочерки и подсказки превращаются в {{поля}}.

Мы «Оператор», ОСББ «Установа». Вызывается из prepare_templates.py, что куда подставляется:
docs/costs.md.
"""
import re

from docx import Document
from docx.oxml.ns import qn

from tools.prepare_lease import COMPANY, DATE, SIGNATURE_LINE, apply, clear_red, unfilled
from tools.prepare_template import loop_row, strip_links, text_of
from tools.prepare_templates import put, remove_yellow, right_align, round_sizes, set_text

# пустая дата без кавычек: __ ______ 202_
BARE_DATE = r"__\s*_+\s*202[_\d]?"
HINT = r"\s*\((?:вибрати|обрати) щось одне,\s*червоний текст видалити\)"

RULES = [
    (r"(\bв\s*\)\s*)в особі", ""),  # опечатка «в ) в особі», в готовых договорах её убирают
    # КА
    (r"(Об.єднання співвласників багатоквартирного будинку\s*\"_+\")", "{{kp_name}}"),
    (r"Установою:\s*(_+\s*“_+”)", " {{kp_name}}"),
    (r"УСТАНОВА:\s*(ОСББ\s*«_+»)", "{{kp_short_name}}"),
    (r"в особі\s+([Гг]олови [Пп]равління\s*_+|_+\s+_+)", "{{kp_signer_genitive}}"),
    (r"Установа (має статус\s*вказати.*?видалити[ .]*|має статус\s*вказати.*$)", "{{kp_tax_status}}."),
    (r"(Вказати ел\. пошту.*?видалити[ .]*)$", "{{kp_email}}."),
    # наша сторона, когда подписывает представитель
    (r"в особі +представника +(_+)", "{{nb_rep}}"),
    (r"[Дд]овіреності\s*№\s*(_+)\s*від\s*(_+-?)", "{{nb_proxy_number}}", "{{nb_proxy_date}}"),
    # номера и даты
    (r"^\s*(?:ДОГОВІР|Договір) №\s*(_+)", "{{contract_number}}"),
    (r"^\s*(?:ДОДАТКОВА |Додаткова )?(?:УГОДА|Угода) №\s*(_+)", "{{doc_number}}"),
    (r"^\s*(?:АКТ\s*|Акт (?:введення|про завершення)[^№]*)№\s*(_+)", "{{doc_number}}"),
    (r"додаткову угоду\s*№\s*(_+)\s*від\s*(%s)" % BARE_DATE, "{{doc_number}}", "{{act_date}}"),
    (r"(?:[Дд]оговору|[Дд]оговір|[Дд]оговором)[^№_{]{0,80}№\s*(_+)", "{{contract_number}}"),
    (r"^\s*№\s*(_+)\s*від", "{{contract_number}}"),
    (r"\{\{contract_number\}\}\s*від\s*(%s|%s)" % (DATE, BARE_DATE), "{{contract_date}}"),
    (r"^\s*від\s+(%s)\s*року\s*$" % DATE, "{{contract_date}}"),
    (r"^\s*(м\. Київ)", "{{city_top}}"),
    (r"^\s*(м\.\s*_+)", "{{city_full}}"),
    (r"Місце складання:\s*(_+)", "{{city}}"),
    # прекращение, каникулы, приостановка
    (r"з\s*(%s) року припинити" % DATE, "{{end_date}}"),
    (r"строку дії Договору є\s*(%s)" % DATE, "{{last_day}}"),
    (r"діє по\s*(%s)" % DATE, "{{holiday_to}}"),
    (r"За період з (\d\d \S+ \d{4}) року по (\d\d \S+ \d{4}) року", "{{suspend_from}}", "{{suspend_to}}"),
    (r"за (\S+ \d{4} року) становить (\d[^()]*\([^)]*\)), (у тому числі ПДВ)",
     "{{resume_month}}", "{{resume_amount}}", "{{vat_included}}"),
    (r"починаючи з (\d\d \S+ \d{4}) року", "{{suspend_from}}"),
    # выбор из двух
    (r"(змінити \(збільшити/зменшити(?:%s)?\s*\))" % HINT, "{{price_change}}"),
    (r"(включити/виключити у таблицю/з таблиці(?:%s)?)" % HINT, "{{territory_action}}"),
    (r"(з ПДВ(?: або |/)без ПДВ%s)" % HINT, "{{vat}}"),
    (r"(_+ грн\. _+ коп\.)", "{{total_short}}"),
    (r"(з [ув]рахуванням та сплатою або без [ув]рахування та сплати ПДВ)", "{{vat_phrase}}"),
    (r"(%s)" % HINT, ""),
]

# реквизиты ОСББ
LINES = [
    (r"^\s*(ОСББ\s*(?:«_+»|\"_+\"|_+))\s*$", "{{kp_short_name}}"),
    (r"^\s*(_+\s*\"\s*_+\s*\")\s*$", "{{kp_short_name}}"),
    (r"(?s)^\s*(_+,\s*(?:(?:м\.|місто)\s*)?_+,\s*вул\.\s*_+,\s*буд\.\s*_+,?)", "{{kp_address}}"),
    (r"ЄДРПОУ:?(\s*_+)", " {{kp_edrpou}}"),
    (r"(?:р/р:?|IBAN:?)\s*((?:UA)?_+)", "{{kp_iban}}"),
    (r"(АТ КБ «_+»)", "{{kp_bank}}"),
    (r"ІПН\s*№?(\s*_+)", " {{kp_vat}}"),
    (r"^\s*[Тт]ел\.?\s*(_+)", "{{kp_phone}}"),
    (r"^\s*(?:e-?mail)\s*:\s*(_+)", "{{kp_email}}"),
    (r"Відповідальний\s+менеджер(\s*_[_ ]*)\s*$", " {{manager_name}} {{manager_phone}}"),
    (r"№ телефону\s*(_+)", "{{kp_accountant_phone}}"),
    (r"^\s*(_+ /_*/?)\s*$", "______________ /{{kp_short}}/"),
    # «Зразок факсиміле»: слева КА, справа наш директор
    (r"^\s*(_+ «_+»)\s+Директор", "{{kp_signer_position}} {{kp_short_name}}"),
    (r"^\s*(_+\s+_+)\s+_+\s*[А-ЯІЇЄ][а-яіїє']+ [А-ЯІЇЄ']+\s*$", SIGNATURE_LINE),
]

# форма ежемесячного акта в приложении к договору: вместо прочерков там слова
FORM_LINES = [
    ("Найменування Установи", "{{kp_name}}"),
    ("Адреса Установи", "{{kp_address}}"),
    ("Код ЄДРПОУ Установи", "ЄДРПОУ {{kp_edrpou}}"),
    ("Розрахунковий рахунок Установи", "IBAN: {{kp_iban}}"),
    ("Телефон Установи", "тел. {{kp_phone}}"),
    ("Електронна пошта Установи", "e-mail: {{kp_email}}"),
    ("Посада, Підпис керівника Установи", "{{kp_signer_position}} " + SIGNATURE_LINE),
]
# остаются пустыми: форма ежемесячного акта и образцы факсимиле
FORM_BLANKS = ("Акт-перелік", "- представник", "|___ грн.", "___ грн.", "Загальний розмір суми",
               "Послуги з", "січень 202", "Поштомат №")

# остаются как есть: линия с фамилией нашего подписанта («__ Ім'я ПРІЗВИЩЕ», «__ І.І. Прізвище»,
# в том числе в косых чертах) и подпись КА в косых чертах
SIGNATURES = re.compile(r"_\s*/?\s*(?:[А-ЯІЇЄ][а-яіїє']+ [А-ЯІЇЄ']{3,}|[А-ЯІЇЄ]\.\s?[А-ЯІЇЄ]\.\s?[А-ЯІЇЄ][а-яіїє']+)/?\s*$"
                        r"|_ /\{\{kp_short\}\}/")

TABLES = {
    "act_start": ["place", "config", "spot", "price"],
    "act_end": ["place", "config", "spot"],
    "act_keys": ["place", "key", "key_qty", "key_cost"],
    "du_price": ["place", "config", "spot", "price"],
    "du_territory": ["place", "config", "spot", "price"],
    "du_holiday": ["place", "config", "spot", "price"],
}


def cell_of(p):
    return next(p.iterancestors(qn("w:tc")), None)


def territory_table(doc, columns):
    texts = ["{{r.n}}"] + ["{{r.%s}}" % c for c in columns]
    if columns[-1] == "price":
        texts[-1] += "{% if r.price %} грн.{% endif %}"
    for table in doc.element.body.iter(qn("w:tbl")):
        rows = table.findall(qn("w:tr"))
        if text_of(rows[0]).startswith("№ п/п"):
            loop_row(table, rows[1], texts)
            return True
        if text_of(rows[0]).startswith("1") and "Поштома" in text_of(rows[0]):  # таблица без заголовка
            loop_row(table, rows[0], texts)
            return True
    return False


def next_text(p):
    """Следующий непустой абзац в той же ячейке."""
    after = p.getnext()
    while after is not None and not text_of(after).strip():
        after = after.getnext()
    return "" if after is None else text_of(after).strip()


def requisites_title(p):
    """В колонке ОСББ в одном оригинале вместо названия осталось «ТОВ «___»»."""
    if text_of(p).strip() != "Товариство з обмеженою відповідальністю":
        return
    after = p.getnext()
    while after is not None and not text_of(after).strip():
        after = after.getnext()
    if after is not None and re.fullmatch(r"\s*«_+»\s*", text_of(after)):
        set_text(p, "{{kp_name}}")
        after.getparent().remove(after)


def prepare_costs(src, dst, name):
    """-> (найденные в шаблоне наши реквизиты, прочерки без правила)."""
    doc = Document(src)
    document = re.match(r"costs_(\w+?)_osbb_", name).group(1)
    signer = name.rsplit("_", 1)[1]
    date_field = "{{contract_date}}" if document == "contract" else "{{act_date}}"
    found, left = {}, []
    strip_links(doc)
    round_sizes(doc)
    for p in list(doc.element.body.iter(qn("w:p"))):
        requisites_title(p)

    form = False
    previous = ""
    cell, blanks = None, 0  # прочерки подряд в колонке ОСББ: адрес, потом должность
    theirs = set()  # ячейки с реквизитами и подписью ОСББ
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

        here = cell_of(p)
        if here is not cell:
            cell, blanks = here, 0
        if here is not None and re.match(r"(УСТАНОВА|Установа|ОСББ|Найменування Установи)", original):
            theirs.add(here)
        if form:
            for start, new in FORM_LINES:
                if original.startswith(start):
                    set_text(p, new)
                    break
        apply(p, RULES if not form else [r for r in RULES if "total_short" not in r[1] and "vat_phrase" not in r[1]])
        apply(p, LINES)
        if re.fullmatch(r"ПІП[\s_]+", original):
            who = "kp_accountant_name" if "бухгалтерського" in previous else "manager_name"
            put(p, r"^\s*ПІП\s*(_[_ ]*)", "{{%s}}" % who)
        elif original in ("Директор", "Голова правління", "Голова Правління") and here is not None \
                and (here in theirs or "ТОВ" not in text_of(here)):
            following = p.getnext()
            if following is not None and "Андрій" not in text_of(here):
                set_text(p, "{{kp_signer_position}}")
        elif re.fullmatch(r"_+", original):
            if previous.startswith("Відповідальний менеджер"):
                set_text(p, "{{manager_name}} {{manager_phone}}")
            elif re.fullmatch(r"_+\s+_+|_+ /_*/?", next_text(p)):
                set_text(p, "{{kp_signer_position}}")  # над линией подписи КА стоит должность
            elif previous.startswith("Представник"):
                if signer == "rep":
                    set_text(p, "______________ {{manager_short}}")
            elif here is not None and "ЄДРПОУ" not in previous and re.match(r"_+\s*\"", previous):
                set_text(p, "{{kp_address}}")  # вторая строка реквизитов, после названия
        elif re.fullmatch(r"_+\s+_+\s*–?", original):
            if previous.startswith("Представник"):
                if signer == "rep":
                    set_text(p, "______________ {{manager_short}}")
            elif here is not None:
                set_text(p, SIGNATURE_LINE)
        if not form:  # дата ежемесячного акта своя каждый раз
            apply(p, [(r"(%s)" % DATE, date_field)])
        # дата без пробела перед «р.» и «року»
        for field in ("contract_date", "act_date", "end_date", "last_day", "holiday_to", "nb_proxy_date"):
            put(p, r"\{\{%s(\}\})(?=р)" % field, "}} ")
        put(p, r"\{\{contract_number(\}\})(?=від)", "}} ")
        clear_red(p)
        right_align(doc, p)
        if unfilled(p) and not SIGNATURES.search(text_of(p)) \
                and not (form and original.startswith(FORM_BLANKS)):
            left.append((p, text_of(p).strip()))
        previous = original

    if document in TABLES and not territory_table(doc, TABLES[document]):
        raise ValueError(f"{src}: не найдена таблица территорий")
    remaining = set(doc.element.body.iter(qn("w:p")))
    left = [text for p, text in left if p in remaining and unfilled(p) and "{%" not in text_of(p)]
    remove_yellow(doc)
    doc.save(dst)
    return found, left
