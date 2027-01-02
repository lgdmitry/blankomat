"""Шаблоны аренды и субаренды: прочерки, красные подсказки и примеры в таблицах превращаются в {{поля}}.

Вызывается из prepare_templates.py. Что куда подставляется: docs/lease_fop.md, lease_fiz.md, lease_tov.md и sublease.md.
"""
import re

from docx import Document
from docx.oxml.ns import qn

from tools.prepare_template import loop_row, strip_links, text_of
from tools.prepare_templates import put, remove_yellow, right_align, round_sizes, set_text

# пустая дата: «__» ______ 202_ (встречается и с уже вписанным годом)
DATE = r"[«“]\s*_+\s*[»”]\s*_+\s*202[_\d]{0,2}"
HOLIDAY = r"_+ _+ 202_"

# Наши реквизиты: что вписано в шаблоне, берётся из настроек.
COMPANY = [
    (r"в особі +директора? ([^_{]+?), (?:який|що) діє", "company_director"),
    (r"^\s*(\d{5}, м\. [^_]+?)\s*$", "company_address"),
    (r"ЄДРПОУ:?\s*(\d{8})", "company_code"),
    (r"(?:IBAN:?|р/р)\s*(UA\d{27})", "company_iban"),
    (r"ІПН:?\s*(?:№\s*)?(\d{10,12})", "company_vat"),
    (r"e-?mail\s*:\s*([^\s_{]+@[^\s_{]+)", "company_email"),
    (r"[Тт]ел\.:?\s*(\d[\d \-()]+\d)", "company_phone"),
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
    # преамбула физлица
    (r"громадянин України\s*(_+)", "{{kp_name}}"),
    (r"паспорт\s+(серія\s*_+\s*№\s*_+), виданий\s*(_+)", "{{kp_passport}}", "{{kp_passport_by}}"),
    (r"картки платника податків\s*(_+)", "{{kp_code}}"),
    (r"зареєстрована за адресою:\s*(_+)", "{{kp_address}}"),
    (r"в особі представника\s*(_+(?: +_+)*),", "{{nb_rep}}"),
    (r"[Дд]овіреності\s*№\s*(_+)\s*від\s*([_.]+(?:202_*)?)", "{{nb_proxy_number}}", "{{nb_proxy_date}}"),
    (r"ДОГОВІР №\s*(_+)", "{{contract_number}}"),
    (r"ДОДАТКОВА\s+УГОДА\s*№\s*(_+)", "{{doc_number}}"),
    (r"^\s*АКТ\s*№\s*(_+(?: +_+)*)", "{{doc_number}}"),
    (r"^\s*(м\.\s*_+)", "{{city_full}}"),  # «м.» добавит программа, в селе нужно «с.»
    (r"загальною площею\s*(_+)\s*кв", "{{total_area}}"),
    (r"з\s*(%s) року припинити" % DATE, "{{end_date}}"),
    (r"канікул з (%s) року по (%s)" % (HOLIDAY, HOLIDAY), "{{holiday_from}}", "{{holiday_to}}"),
    # красные подсказки
    (r"на підставі\s*((?:права власності, що підтверджується відповідними договорами )?"
     r"вказати підставу.*?видалити\.*)", "{{premises_basis}}."),
    (r"(Вказати ел\. пошту.*?видалити[ .]*)$", "{{kp_email}}."),
    (r"(змінити \(збільшити/зменшити.*?видалити\.\))", "{{price_change}}"),
    (r"\((з(?:і сплатою)? (?:ПДВ )?або без сплати ПДВ\..*?видалити\.)\)", "{{vat}}"),
    (r"складає (150 \(.*?коп\. без сплати або зі сплатою ПДВ.*?видалити\.\)?\.?)", "{{rent}} {{vat}}."),
    # акт с льготными месяцами: названия месяцев в оригинале вписаны словами
    (r"за\s+(_+\s*вересень\s+202[_\d]р\._*)", "{{grace_month_1}}"),
    (r"за\s+(_+\s*жовтень\s+202(?:_(?:\s+_+)?|\d_*))", "{{grace_month_2}}"),
    (r"з\s+(_+\s*листопада\s+202[_\d]р\._*)", "{{grace_month_3}}"),
    (r"розмір щомісячної орендної плати складає (150 \(.*?коп\.)", "{{rent}}"),  # точка из «коп.»
    # у физлиц сумма без выбора «с НДС или без»
    (r"складає (150 \(.*?коп\.)\s*$", "{{rent}}"),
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
    (r"^\s*в (АТ «_+»)", "{{kp_bank}}"),  # название банка вводится целиком
    (r"^\s*в (_+)\s*$", "{{kp_bank}}"),
    (r"^\s*тел\. №\s*(_+)", "{{kp_accountant_phone}}"),
    (r"^\s*(?:Тел\./факс|[Тт]ел\.?):?\s*(_+)", "{{kp_phone}}"),
    (r"^\s*(?:email|e-mail):\s*(_+)", "{{kp_email}}"),
    (r"Відповідальний\s+менеджер(\s*_[_ ]*)\s*$", " {{manager_name}} {{manager_phone}}"),
    (r"^\s*Представник(\s*_[_ ]*\.?)\s*$", " ______________ {{manager_short}}"),
    (r"^\s*(_+\s+_+\._+\.?\s*_+|_+\s+_+)\s*$", "______________ {{kp_short}}"),
]

# форма акта в приложении к договору: вместо прочерков там слова
LESSOR = {"fop": "Фізична особа – підприємець {{kp_name}}", "fiz": "Фізична особа – громадянин України {{kp_name}}",
          "tov": "{{kp_name}}"}
SIGNATURE_LINE = "______________ {{kp_short}}"
SIGNATURE_TOV = "{{kp_signer_position}} " + SIGNATURE_LINE
FORM_LINES = [
    ("РНОКПП Орендодавця", "РНОКПП {{kp_code}}"),
    ("Підпис Орендодавця", "______________ {{kp_short}}"),
    ("Адреса Орендодавця", "{{kp_address}}"),
    ("Код ЄДРПОУ Орендодавця", "РНОКПП {{kp_code}}"),
    ("Розрахунковий рахунок Орендодавця", "IBAN: {{kp_iban}}"),
    ("Телефон Орендодавця", "тел. {{kp_phone}}"),
    ("email Орендодавця", "e-mail: {{kp_email}}"),
    ("Електронна пошта Орендодавця", "e-mail: {{kp_email}}"),
    ("Посада, Підпис керівника Орендодавця", "______________ {{kp_short}}"),
]

FORM_LINES_TOV = [
    ("Код ЄДРПОУ Орендодавця", "ЄДРПОУ {{kp_edrpou}}"),
    ("Посада, Підпис керівника Орендодавця", SIGNATURE_TOV),
]

# реквизиты юрлица
LINES_TOV = [
    (r"^\s*(ТОВ\s*«\s*_+\s*»)\s*$", "{{kp_short_name}}"),
    (r"ЄДРПОУ:?(\s*_+)", " {{kp_edrpou}}"),
    (r"(?s)^\s*(Юр\.\s*[Аа]дреса.*_.*?)\s*$", "Юр. адреса: {{kp_address}}"),
    (r"^\s*(Директор[\s_.]*_[\s_.]*)$", SIGNATURE_TOV),  # у нашего директора в строке есть фамилия
]
# преамбула юрлица: только абзац с «Орендодавець», у нашей стороны те же слова
PREAMBLE_TOV = [
    (r"(Товариство з обмеженою відповідальністю\s*«\s*_+\s*»)", "{{kp_name}}"),
    (r"в особі (директора\s*_+|_+(?:\s+_+)*)", "{{kp_signer_genitive}}"),
    (r"що діє на підставі (Статуту|_+)", "{{kp_signer_basis}}"),
]

# пролонгация: свои формы дат и пустые подписи вместо прочерков в реквизитах
PROLONG = [
    (r"від\s+([«“]\s*[»”]\s*_+\s*20__)", "{{contract_date}} "),
    (r"^\s*(м\. Київ)", "{{city_top}}"),
    (r"([«“]__[»”]\s*_+\s*_+)\s*р\.", "{{act_date}} "),
    (r"дію Договору до (__\s*_+\s*_+)", "{{prolong_to}}"),
    (r"і діє до (__\s*_+\s*_+)\s*р\.", "{{prolong_to}} "),
    (r"(?s)^\s*(_+\s*Код за ЄДРПОУ:)", "{{kp_address}}\nКод за ЄДРПОУ: {{kp_edrpou}}"),
    (r"^\s*IBAN(:)\s*$", ": {{kp_iban}}"),
    (r"(?s)^\s*ІПН(:)\s*тел\.(:)\s*$", ": {{kp_vat}}", ": {{kp_phone}}"),
    (r"^\s*e-mail(:)\s*$", ": {{kp_email}}"),
]
# наша сторона в пролонгации: (в особі, на підставі, должность, подпись)
OUR_SIDE = {
    "director": ("директора {{company_director}}", "Статуту", "Директор", "______________"),
    "rep": ("представника {{nb_rep}}", "Довіреності № {{nb_proxy_number}} від {{nb_proxy_date}} року",
            "Представник", "______________ {{manager_short}}"),
}

# субаренда: пролонгация у ФОП
SUB_PROLONG = [
    (r"^\s*(м\. Київ)", "{{city_top}}"),
    (r"дію Договору до ([«“]_+[»”]\s*_+\s*20__)", "{{prolong_to}}"),
    (r"і діє до ([«“]_+[»”]\s*_+\s*202_)\s*р\.", "{{prolong_to}}"),
    (r"викласти п\.\s*(_+) Договору", "{{prolong_clause}}"),
    (r"^\s*«(_+)\. Договір набирає", "{{prolong_clause}}"),
    (r"обмежена (_+ \(_+\))", "{{prolong_count}}"),
]
# субаренда: приостановка оплаты; сроки и сумма в оригинале вписаны примером
SUSPEND = [
    (r"^\s*(м\. Київ)", "{{city_top}}"),
    (r"^\s*від\s+(%s)\s*року\s*$" % DATE, "{{contract_date}}"),
    (r"додаткову угоду\s*№\s*(_+)\s*від\s*(__\s*_+\s*202_)", "{{doc_number}}", "{{act_date}}"),
    (r"приміщення\s*№\s*(_+)\s*від\s*(__\s*_+\s*202_)", "{{contract_number}}", "{{contract_date}}"),
    (r"За період з (\d\d \S+ \d{4}) року по (\d\d \S+ \d{4}) року", "{{suspend_from}}", "{{suspend_to}}"),
    (r"плата за (\S+ \d{4} року) становить (\d[^()]*\([^)]*\)), (у тому числі ПДВ)",
     "{{resume_month}}", "{{resume_amount}}", "{{vat_included}}"),
    (r"починаючи з (\d\d \S+ \d{4}) року", "{{suspend_from}}"),
    (r"^\s*(_+, місто _+, вул\. _+, буд\. _+,?)", "{{kp_address}}"),
    (r"(АТ КБ «_+»)", "{{kp_bank}}"),
    (r"ІПН №\s*(_+)", " {{kp_vat}}"),
]

# эти строки формы ежемесячного акта остаются пустыми
FORM_BLANKS = ("АКТ наданих послуг", "- представник", "- дпредставник",  # опечатка в одном оригинале
               "___ грн.", "Загальний розмір орендної плати",
               "Загальний розмір суборендної плати за _", "Сума ПДВ")

# акт при смерти КА это заполненный образец: всё вписанное заменяется полями
DEATH = [
    (r"^\s*АКТ №\s*(\d+)", "{{doc_number}}"),
    (r"^\s*(м\. [^_{«“\t]+?)\s*$", "{{city_full}}"),
    (r"^\s*([«“]\d\d[»”] \S+ \d{4})(?= ?р)", "{{act_date}}"),
    (r"приміщення № (\S+) від ([«“]\d+[»”] \S+ \d{4})", "{{contract_number}}", "{{contract_date}} "),
    (r"смерть Орендодавця \(?([^)]*?№\s*\d+)", "{{death_certificate}}"),
    (r"загальною площею (\d+) кв", "{{total_area}}"),
]

PLACE = "{{r.place}}{% if r.area %}, площа {{r.area_text}} м2{% endif %}"
ROW = ["{{r.n}}", PLACE, "{{r.config}}", "{{r.spot}}", "{{r.price}}{% if r.price %} грн.{% endif %}",
       # две последние колонки есть только в акте «Мережа»
       "{% if r.basis %}{{r.basis}}{% else %}Договір оренди №_____ від ___________, укладений між "
       "______________ та ______________, який діє до _____{% endif %}",
       "Діє до {% if r.term %}{{r.term}}{% else %}___________{% endif %}"]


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


def prolong_signatures(doc, signer):
    """Две колонки подписей внизу: слева КА, справа мы. В каждой должность и пустая линия."""
    table = list(doc.element.body.iter(qn("w:tbl")))[-1]
    theirs, ours = table.findall(qn("w:tr"))[-1].findall(qn("w:tc"))
    for cell, title, line in ((theirs, "{{kp_signer_position}}", "______________ {{kp_short}}"),
                              (ours, *OUR_SIDE[signer][2:])):
        first, second = [p for p in cell.iter(qn("w:p")) if text_of(p).strip()]
        set_text(first, title)
        set_text(second, line)


def next_filled(p):
    after = p.getnext()
    while after is not None and not text_of(after).strip():
        after = after.getnext()
    return after


def position_title(p):
    """«Директор» над подписью КА: должность у подписанта может быть другой."""
    after = next_filled(p) if text_of(p).strip() == "Директор" else None
    if after is not None and re.fullmatch(r"[\s_.]*_[\s_.]*", text_of(after)):
        set_text(p, "{{kp_signer_position}}")


def join_title(p):
    """«Товариство з обмеженою відповідальністю» и прочерк под ним это одно название."""
    if text_of(p).strip() != "Товариство з обмеженою відповідальністю":
        return
    after = next_filled(p)
    if after is not None and re.fullmatch(r"\s*«?\s*_+\s*»?\s*", text_of(after)):
        set_text(p, "{{kp_name}}")
        after.getparent().remove(after)


def unfilled(p):
    """Прочерк, для которого нет правила. Линии подписей оставляются нарочно."""
    text = re.sub(r"\{\{.*?\}\}|\{%.*?%\}", "", text_of(p))
    signature = r"\s*(?:Директор|Представник)?[\s_.]*(?:[А-ЯІЇЄ][а-яіїє']+ [А-ЯІЇЄ']+)?\s*"
    return "_" in text and not re.fullmatch(signature, text)


def prepare_lease(src, dst, name):
    """-> (найденные в шаблоне наши реквизиты, прочерки без правила)."""
    doc = Document(src)
    family, document, kind = re.match(r"(lease|sublease)_(\w+?)_(fop|fiz|tov)_", name).groups()
    signer = name.rsplit("_", 1)[1]
    sublease = family == "sublease"
    # так КА называется в тексте; в аренде «Орендар» это мы
    role, of_role = ("Орендар", "Орендаря") if sublease else ("Орендодавець", "Орендодавця")
    form_lines = [("Найменування Орендодавця", LESSOR[kind]), *(FORM_LINES_TOV if kind == "tov" else []), *FORM_LINES]
    form_lines = [(start.replace("Орендодавця", of_role), new) for start, new in form_lines]
    tax_status = [(role + r" підтверджує, що (має статус .*?видалити[ .]*)$", "{{kp_tax_status}}.")]
    own_prolong = document == "du_prolong" and not sublease
    date_field = "{{contract_date}}" if document == "contract" else "{{act_date}}"
    found, left = {}, []
    strip_links(doc)
    round_sizes(doc)

    if own_prolong:
        prolong_signatures(doc, signer)
    if kind == "tov":
        for p in list(doc.element.body.iter(qn("w:p"))):
            # вторая строка юридического адреса: весь адрес будет в первой
            if re.fullmatch(r"\s*м\.\s*_+,\s*вул\.\s*_+,\s*буд\.\s*_+\s*", text_of(p)):
                p.getparent().remove(p)
            else:
                join_title(p)
                if not own_prolong:  # там обе подписи уже расставил prolong_signatures
                    position_title(p)

    form = witnesses = False
    previous = ""
    address_next = False  # имя КА в заголовке реквизитов уже было, голый прочерк это адрес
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

        if re.match(r"(ФОП\s*_|ТОВ\s*«\s*_|Фізична особа\s*[-–—]\s*громадянин України\s*_)", original) \
                and len(original) < 90:
            address_next = True
        if document == "act_death":
            apply(p, DEATH)
            if witnesses and "_" in original:
                # подписи людей компании: дальнейшие правила приняли бы линию за подпись ФОП
                set_text(p, "______________________ ______________________")
                continue
            witnesses = witnesses or "складено представниками" in original
        if own_prolong:
            apply(p, PROLONG)
            if "«Орендар»" in original:
                put(p, r"в особі (_+), що діє на підставі (_+)", *OUR_SIDE[signer][:2])
        elif document == "du_prolong":
            apply(p, SUB_PROLONG)
        elif document == "du_suspend":
            apply(p, SUSPEND)
        if document == "act_network":
            put(p, r"^\s*АКТ\s*№\s*(1)\s*$", "{{doc_number}}")  # в оригинале вписан номер
        if kind == "tov":
            if f"«{role}»" in original or f"далі - {role})" in original:
                apply(p, PREAMBLE_TOV)
            apply(p, LINES_TOV)
        apply(p, REFERENCES)
        if form:
            for start, new in form_lines:
                if original.startswith(start):
                    set_text(p, new)
                    break  # правило юрлица стоит раньше общего
        else:
            apply(p, tax_status + BODY)
            if document == "contract":
                put(p, r"^\s*(м\. Київ)\s*$", "{{city_top}}")  # место заключения в шапке
            if re.fullmatch(r"ПІП[\s_]+", original):
                who = "kp_accountant_name" if "бухгалтерського" in previous else "manager_name"
                put(p, r"^\s*ПІП\s*(_[_ ]*)", "{{%s}}" % who)
            elif re.fullmatch(r"_+", original) and (
                    previous in ("Директор", "{{kp_signer_position}}")
                    or found.get("company_email", "\n") in previous):  # под нашими контактами
                set_text(p, SIGNATURE_LINE)  # это линия подписи КА, а не его название
            elif re.fullmatch(r"_+", original) and not own_prolong and not previous.startswith("email"):
                # голый прочерк в реквизитах: после названия идёт адрес, иначе это название
                # в ДУ заголовок и остальные реквизиты в разных строках таблицы, между ними колонка компании
                put(p, r"(_+)", "{{kp_address}}" if address_next or (previous.startswith("ФОП") and "_" in previous)
                    else "{{kp_name}}")
                address_next = False
            else:
                apply(p, LINES)
            apply(p, [(r"(%s)" % DATE, date_field)])
        # «30» грудня 2026р. -> с пробелом перед «р.» и «року»
        for field in ("contract_date", "act_date", "end_date", "nb_proxy_date", "holiday_from", "holiday_to"):
            put(p, r"\{\{%s(\}\})(?=р)" % field, "}} ")
        # в оригиналах прочерк бывает вплотную к соседнему слову
        put(p, r"РНОКПП(\{\{)", " {{")
        put(p, r"підприємець(\{\{)", " {{")
        put(p, r"\{\{contract_number(\}\})(?=від)", "}} ")
        if "{{kp_address}}" in text_of(p):
            address_next = False  # следующий голый прочерк уже не адрес
        clear_red(p)
        right_align(doc, p)
        if unfilled(p) and not (form and original.startswith(FORM_BLANKS)):
            left.append((p, text_of(p).strip()))
        previous = original

    # вторая строка адреса в акте возврата: весь адрес уже в первой
    for p in list(doc.element.body.iter(qn("w:p"))):
        if re.fullmatch(r"\s*вул\. _+, буд\. _+\s*", text_of(p)):
            p.getparent().remove(p)

    tables = ["act_accept", "act_network", "act_grace", "act_return", "act_death", "du_price"]
    if sublease and kind == "fop":
        tables.append("du_holiday")  # здесь это временное снижение платы по помещениям
    if document in tables and not premises_table(doc):
        raise ValueError(f"{src}: не найдена таблица «№ п/п»")
    # удалённые абзацы (примеры в таблице, вторая строка адреса) в отчёт не попадают
    remaining = set(doc.element.body.iter(qn("w:p")))
    left = [text for p, text in left if p in remaining and "{%" not in text_of(p)]

    # адрес почты компании встречается и внутри текста
    if email := found.get("company_email"):
        for p in doc.element.body.iter(qn("w:p")):
            while put(p, "(%s)" % re.escape(email), "{{company_email}}"):
                pass

    remove_yellow(doc)
    doc.save(dst)
    return found, left
