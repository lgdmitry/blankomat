"""Шаблоны услуг по содержанию мест размещения (УК): прочерки и подсказки превращаются в {{поля}}.

КА «Виконавець», мы «Замовник». Вызывается из prepare_templates.py, что куда подставляется:
docs/service.md.
"""
import re

from docx import Document
from docx.oxml.ns import qn

from tools.prepare_costs import BARE_DATE, HINT, SIGNATURES, next_text, requisites_title, territory_table
from tools.prepare_lease import DATE, SIGNATURE_LINE, apply, clear_red, unfilled
from tools.prepare_template import strip_links, text_of
from tools.prepare_templates import put, remove_yellow, right_align, round_sizes, set_text

ANY_DATE = "(?:%s|%s)" % (DATE, BARE_DATE)

# Наши реквизиты: что вписано в шаблоне, берётся из настроек.
COMPANY = [
    (r"особі +[Дд]иректора +([^_{]+?),? (?:який|що) діє", "company_director"),
    (r"^\s*(\d{5}\s*, м\. [^_]+?)\s*$", "company_address"),
    (r"ЄДРПОУ:?\s*(\d{8})", "company_code"),
    (r"(?:IBAN:?|р/р)\s*(UA\d{27})", "company_iban"),
    (r"ІПН:?\s*(?:№\s*)?(\d{10,12})", "company_vat"),
    (r"e-?mail\s*:\s*([^\s_{]+@[^\s_{]+)", "company_email"),
    (r"[Тт]ел\.:?\s*(\d[\d \-()]+\d)", "company_phone"),
]

RULES = [
    # КА
    (r"((?:Товариство з обмеженою відповідальністю|ТОВ)\s*[“«\"]_+[”»\"])", "{{kp_name}}"),
    (r"в особі\s+(директора\s*_+(?:\s+_+)*|_+\s+_+)", "{{kp_signer_genitive}}"),
    (r"на підставі\s+(_+)", "{{kp_signer_basis}}"),
    (r"(\(зазначити платником[^()]*\))", "{{kp_tax_payer}}"),
    (r"(Вказати ел\. пошту.*)$", "{{kp_email}}."),
    # наша сторона, когда подписывает представитель; в двух оригиналах вписана старая доверенность
    (r"особі +представника,? +(_+)", "{{nb_rep}}"),
    (r"[Дд]овіреності\s*№\s*(\d[\d/\-]*|_+)\s*від\s*(\d\d\.\d\d\.\d{4}|_+(?:202\d)?)",
     "{{nb_proxy_number}}", "{{nb_proxy_date}}"),
    # номера и даты
    (r"^\s*ДОГОВІР №\s*(_+)", "{{contract_number}}"),
    (r"^\s*(?:ДОДАТКОВА |Додаткова )?(?:УГОДА|Угода)\s*№\s*(_+\d*_*)", "{{doc_number}}"),
    (r"^\s*(?:АКТ(?:-ОПИС)?|Акт про завершення надання послуг)\s*№\s*(_+)", "{{doc_number}}"),
    (r"додаткову угоду\s*№\s*(_+)\s*від\s*(%s)" % ANY_DATE, "{{doc_number}}", "{{act_date}}"),
    (r"Акту-опису\s*№\s*(_+)", "{{act_ref}}"),
    # в одном соглашении дата договора стоит перед номером
    (r"обладнання\s+від\s*(%s)\s*р\.\s*№\s*(_+)" % ANY_DATE, "{{contract_date}}", "{{contract_number}}"),
    (r"(?:[Дд]оговору|[Дд]оговір|[Дд]оговором)[^№_{]{0,100}№\s*(_+)", "{{contract_number}}"),
    (r"^\s*№\s*(_+)\s*від", "{{contract_number}}"),
    (r"\{\{contract_number\}\}\s*від\s*(%s)" % ANY_DATE, "{{contract_date}}"),
    (r"^\s*(м\. Київ)", "{{city_top}}"),
    (r"^\s*(м\.\s*_+)", "{{city_full}}"),
    (r"^\s*(_+)(?=\s*[«“]\s*_)", "{{city_full}}"),
    # прекращение, каникулы, приостановка
    (r"з\s*(%s) року припинити" % DATE, "{{end_date}}"),
    (r"строку дії Договору є\s*(%s)" % DATE, "{{last_day}}"),
    (r"діє по\s*([«“]\s*_+\s*[»”]\s*_+\s*202[_\d]?)", "{{holiday_to}}"),
    (r"За період з (\d\d \S+ \d{4}) року по (\d\d \S+ \d{4}) року", "{{suspend_from}}", "{{suspend_to}}"),
    (r"за (\S+ \d{4} року) становить (\d[^()]*\([^)]*\)), (у тому числі ПДВ)",
     "{{resume_month}}", "{{resume_amount}}", "{{vat_included}}"),
    (r"Починаючи з (\S+) місяця.*складає (\d[^()]*\([^)]*\)), (у то\w+ числі ПДВ)",
     "{{month_after}}", "{{place_amount}}", "{{vat_included}}"),
    # количество мест, сумма, НДС
    (r"утримання\s+((?:\d+|_+)\s*\([^)]*\)\s*Місць)", "{{places}}"),
    (r"складає\s+((?:\d+|_+)\s*\([^)]*\)\s*грив\w+\s*(?:\d+|_+)\s*коп\.)", "{{rent}}"),
    (r"\((зі сплатою або без сплати ПДВ)\)", "{{vat_paid}}"),
    (r"(без сплати або зі сплатою ПДВ)", "{{vat_paid}}"),
    (r"(з ПДВ/без ПДВ%s)" % HINT, "{{vat}}"),
    (r"(%s)" % HINT, ""),
]

# реквизиты КА
LINES = [
    (r"^\s*(ТОВ\s*«_+»)\s*$", "{{kp_short_name}}"),
    (r"^\s*((?:_+|\d{5})\s*,\s*(?:(?:м\.|місто)\s*)?(?:_+|Київ)\s*,\s*вул\.\s*_+"
     r"(?:\s*,\s*(?:буд\.\s*)?(?:_+|9-а)\.?)*(?:\s*[,.])?)", "{{kp_address}}"),
    (r"ЄДРПОУ:?(\s*_+)", " {{kp_edrpou}}"),
    (r"(?:р/р:?|IBAN:?)\s*((?:UA ?)?_+)", "{{kp_iban}}"),
    (r"в (АТ «_+»)", "{{kp_bank}}"),
    (r"(АТ КБ «_+»)", "{{kp_bank}}"),
    (r"ІПН\s*№?(\s*_+)", " {{kp_vat}}"),
    (r"[Тт]ел\.\s*(_+)", "{{kp_phone}}"),
    (r"e-?mail\s*:\s*(_+)", "{{kp_email}}"),
    (r"Відповідальний\s+менеджер(\s*_[_ ]*)\s*$", " {{manager_name}} {{manager_phone}}"),
    (r"№ телефону\s*(_+)", "{{kp_accountant_phone}}"),
]

# форма ежемесячного акта в приложении к договору
FORM_LINES = [
    ("Найменування Виконавця", "{{kp_name}}"),
    ("Адреса Виконавця", "{{kp_address}}"),
    ("Код ЄДРПОУ Виконавця", "ЄДРПОУ {{kp_edrpou}}"),
    ("Розрахунковий рахунок Виконавця", "IBAN: {{kp_iban}}"),
    ("Телефон Виконавця", "тел. {{kp_phone}}"),
    ("Електронна пошта Виконавця", "e-mail: {{kp_email}}"),
    ("Посада, підпис керівника Виконавця", "{{kp_signer_position}} " + SIGNATURE_LINE),
]
# в форме заполняется только постоянное: договор и город; акт, месяц и суммы каждый раз свои
FORM_RULES = [
    (r"^\s*Договір:\s*№\s*(_+)", "{{contract_number}}"),
    (r"\{\{contract_number\}\}\s*від\s*(%s)" % DATE, "{{contract_date}}"),
    (r"Місце складання:\s*(_+)", "{{city}}"),
]
FORM_BLANKS = ("АКТ наданих", "- представник", "___ грн.", "Послуга утримання", "Послуги", "Загальна", "Сума ПДВ")

TABLES = {
    "act_start": ["place", "config", "spot", "price"],
    "act_end": ["place", "config", "spot"],
    "act_keys": ["place", "key", "key_qty", "key_cost"],
    "du_price": ["place", "config", "spot", "price"],
    "du_holiday": ["place", "config", "spot", "price"],
}


def their_cells(doc):
    """Колонки подписей КА: в них прочерки вместо реквизитов или слово «Виконавець»."""
    cells = set()
    for table in doc.element.body.iter(qn("w:tbl")):
        rows = [row.findall(qn("w:tc")) for row in table.findall(qn("w:tr"))]
        columns = {i for row in rows for i, cell in enumerate(row)
                   if re.search(r"«_+»|ЄДРПОУ[:\s]*_|Виконав", "\n".join(map(text_of, cell.iter(qn("w:p")))))}
        cells.update(cell for row in rows for i, cell in enumerate(row) if i in columns)
    return cells


def prepare_service(src, dst, name):
    """-> (найденные в шаблоне наши реквизиты, прочерки без правила)."""
    doc = Document(src)
    document = re.match(r"service_(\w+?)_tov_", name).group(1)
    signer = name.rsplit("_", 1)[1]
    date_field = "{{contract_date}}" if document == "contract" else "{{act_date}}"
    found, left = {}, []
    strip_links(doc)
    round_sizes(doc)
    theirs = their_cells(doc)
    for p in list(doc.element.body.iter(qn("w:p"))):
        requisites_title(p)

    form = False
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

        cell = next(p.iterancestors(qn("w:tc")), None)
        ka = cell in theirs
        if form:
            for start, new in FORM_LINES:
                if original.startswith(start):
                    set_text(p, new)
                    break
            apply(p, FORM_RULES)
        else:
            apply(p, RULES)
            apply(p, LINES)

        if ka:  # в оригинале строки разбиты пробелами: с настоящим адресом всё съезжает
            apply(p, [(r"( {10,})(?=(?:Код|ЄДРПОУ|р/р|IBAN|ІПН))", "\n")])
        if "{{kp_name}}," in text_of(p):  # перенос после прочерка растягивает строку с названием
            for br in list(p.iter(qn("w:br"))):
                if br.get(qn("w:type")) is None:
                    br.tag, br.text = qn("w:t"), " "
        if re.fullmatch(r"ПІП[\s_]+", original):
            who = "kp_accountant_name" if "бухгалтерського" in previous else "manager_name"
            put(p, r"^\s*ПІП\s*(_[_ ]*)", "{{%s}}" % who)
        elif ka and original == "Директор":
            set_text(p, "{{kp_signer_position}}")
        elif ka and re.fullmatch(r"Директор\s+_+\s+_+", original):
            set_text(p, "{{kp_signer_position}} " + SIGNATURE_LINE)
        elif ka and (re.fullmatch(r"_+\s+(?:__\.__\.\s*)?_+", original)
                     or previous == "Директор" and re.fullmatch(r"_+", original)):
            set_text(p, SIGNATURE_LINE)
        elif not ka and signer == "rep" and re.match(r"Представник[^_]*_", original):
            put(p, r"Представник(?: за довіреністю)?\s*(_[_ ]*\.?)", " ______________ {{manager_short}}")
        elif not ka and signer == "rep" and previous.startswith("Представник") \
                and re.fullmatch(r"_+(?:\s+_+)?", original):
            set_text(p, "______________ {{manager_short}}")
        elif ka and re.fullmatch(r"_+", original) and re.fullmatch(r"_+\s+_+", next_text(p)):
            set_text(p, "{{kp_signer_position}}")

        if not form:  # дата ежемесячного акта своя каждый раз
            apply(p, [(r"(%s)" % DATE, date_field)])
        # дата без пробела перед «р.» и «року»
        for field in ("contract_date", "act_date", "end_date", "last_day", "holiday_to", "nb_proxy_date"):
            put(p, r"\{\{%s(\}\})(?=р)" % field, "}} ")
        put(p, r"\{\{contract_number(\}\})(?=від)", "}} ")
        clear_red(p)
        for r in p.iter(qn("w:r")):  # «1 (одного)» в оригинале красное, но это текст договора
            color = r.find(f"{qn('w:rPr')}/{qn('w:color')}")
            if color is not None and color.get(qn("w:val"), "").upper() == "FF0000" \
                    and "(одного)" in "".join(t.text or "" for t in r.iter(qn("w:t"))):
                color.getparent().remove(color)
        right_align(doc, p)
        signature = SIGNATURES.search(text_of(p)) or re.fullmatch(r"\s*(?:Представник)?[\s_.]+", text_of(p))
        if unfilled(p) and not signature and not (form and original.startswith(FORM_BLANKS)):
            left.append((p, text_of(p).strip()))
        previous = original

    if document in TABLES and not territory_table(doc, TABLES[document]):
        raise ValueError(f"{src}: не найдена таблица мест размещения")
    remaining = set(doc.element.body.iter(qn("w:p")))
    left = [text for p, text in left if p in remaining and unfilled(p) and "{%" not in text_of(p)]
    remove_yellow(doc)
    doc.save(dst)
    return found, left
