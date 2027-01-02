"""Превращает папку рабочих шаблонов (пропуски прочерками) в шаблоны с {{полями}}.

Запуск:  python tools/prepare_templates.py ~/Documents/scans/templates

Вид документа определяется по имени файла: аренда, субаренда, участие в расходах,
содержание мест и сервитут по таблицам из lease_templates.py,
договоры «нам платять» по словам в имени. Остальные файлы пропускаются и перечисляются.
Результат кладётся в templates_docx/ и в git не попадает. После изменения исходных шаблонов запустите скрипт заново.
"""
import copy
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from blankomat import settings  # noqa: E402
from blankomat.fill import TEMPLATES  # noqa: E402
from tools.lease_templates import template_name  # noqa: E402
from tools.prepare_template import loop_row, strip_links, text_of  # noqa: E402


def put(p, pattern, *values):
    """Заменяет группы регулярки на значения, даже если текст разбит на фрагменты."""
    match = re.search(pattern, text_of(p))
    if not match:
        return False
    for group in range(len(values), 0, -1):  # с конца, чтобы позиции не съезжали
        (start, end), value = match.span(group), values[group - 1]
        pos, placed = 0, False
        for r in p.iter(qn("w:r")):
            run = Run(r, None)
            text = run.text
            a, b = max(start - pos, 0), min(end - pos, len(text))
            pos += len(text)
            if a < b:
                run.text = text[:a] + ("" if placed else value) + text[b:]
                placed = True
    return True


def set_text(p, text):
    """Весь абзац одним фрагментом, с оформлением первого непустого."""
    runs = [Run(r, None) for r in p.iter(qn("w:r"))]
    first = next(run for run in runs if run.text.strip())
    for run in runs:
        if run.text:
            run.text = text if run._r is first._r else ""


# Наши реквизиты: что в шаблоне написано буквами и цифрами, берётся из настроек.
COMPANY = [
    (r"в особі [Дд]иректора ([^_]+?), (?:який|що) діє", "company_director"),
    (r"^\s*(\d{5}, м\. [^_]+?)\s*$", "company_address"),
    (r"ЄДРПОУ:?\s*(\d{8})", "company_code"),
    (r"IBAN:\s*(UA\d{27})", "company_iban"),
    (r"ІПН(?: №)?\s*(\d{10,12})", "company_vat"),
    (r"email\s*:\s*([^\s_]+@[^\s_]+)", "company_email"),
    (r"тел\.\s*(\d[\d \-()]+\d)", "company_phone"),
]

FOP = [
    (r"підприємець (_+), РНОКПП (_+)", "{{kp_name}}", "{{kp_code}}"),
    (r"дата реєстрації (_+), номер реєстрації (_+)\)", "{{kp_reg_date}}", "{{kp_reg_number}}"),
]
FIZ = [
    (r"громадянин України (_+),", "{{kp_name}}"),
    (r"паспорт (серія _+ № _+), виданий (_+),", "{{kp_passport}}", "{{kp_passport_by}}"),
    (r"податків (_+)", "{{kp_code}}"),
]
TOV = [
    (r"(Товариство з обмеженою відповідальністю «\s*_+»)", "{{kp_name}}"),
    (r"в особі (директора _+)", "{{kp_signer_genitive}}"),
    (r"що діє на підставі (Статуту)", "{{kp_signer_basis}}"),
]
CITY = r"^\s*м\.\s*(_+)"
CONTRACT = [
    (r"ПОШТОМАТІВ №\s*(_+)", "{{contract_number}}"),
    (CITY, "{{city}}"),
    (r"^\s*м\.\s*(Київ_*)", "{{city_kyiv}}"),
    (r"(_+\s*2026) року", "{{contract_date}}"),
    (r"(«_+»\s*_+\s*202_)", "{{act_date}}"),
    (r"представника (_+\s*),", "{{nb_rep}}"),
    (r"довіреності №\s*(_+)", "{{nb_proxy_number}}"),
    (r"довіреності № \S+ від(\s*_+)", " {{nb_proxy_date}}"),
    (r"поштоматів №\s*(_+)від", "{{contract_number}} "),
    (r"(“_+”\s*_+\s*202_)", "{{contract_date}}"),
    (r"складає (_+ \(_+\))", "{{total}}"),
]
OTHER = {
    "act_return": [
        (r"АКТ №\s*(_+)", "{{doc_number}}"),
        (CITY, "{{city}}"),
        (r"(«_+»\s*_+\s*202_+)", "{{act_date}}"),
        (r"^(Товариство .*?_.*?), далі іменується", "{{party_2}}"),
        (r"поштоматів №\s*(_+)", "{{contract_number}}"),
        (r"(“_+”\s*_+\s*202_)", "{{contract_date}}"),
    ],
    "du_stop": [
        (r"УГОДА №\s*(_+)", "{{doc_number}}"),
        (r"№\s*(_+) від (__\.__\.202_)", "{{contract_number}}", "{{contract_date_digits}}"),
        (r"^\s*м\.(\s*_+)", " {{city}}"),
        (r"з («_+»\s*_+\s*202_) року", "{{end_date}}"),
        (r"(«_+»\s*_+\s*202_) року\s*$", "{{act_date}}"),
        (r"^(_+, в особ.*?), далі іменується", "{{party_2}}"),
    ],
    "du_price": [
        (r"УГОДА №\s*(_+)", "{{doc_number}}"),
        (r"№\s*(_+) від", "{{contract_number}}"),
        (r"від ([«“]\s*_+\s*[»”]\s*_+\s*_+)", "{{contract_date}}"),
        (r"^\s*м\.(\s*_+)", " {{city}}"),
        (r"(«_+»\s*_+\s*2026)", "{{act_date}}"),
        (r"діє на підставі (_+),", "Статуту"),
        (r"^(Фізична особа — підприємець .*\)), з іншої", "{{party_2}}, надалі – «Сторона-2»"),
        (r"складає (\d.*?коп\.)", "{{total}}."),
        (r"(\s*\(В залежності.*\))", ""),
    ],
}

# строки реквизитов Стороны-2 в договоре: по началу строки
PARTY_LINES = [
    (r"^\s*ТОВ\b", "{{kp_short_name}}"),
    (r"^\s*РНОКПП", "РНОКПП {{kp_code}}"),
    (r"^\s*ЄДРПОУ", "ЄДРПОУ: {{kp_edrpou}}"),
    (r"^\s*IBAN", "IBAN: {{kp_iban}}"),
    (r"^\s*email", "email: {{kp_email}}"),
    (r"^\s*тел\.", "тел. {{kp_phone}}"),
    (r"^\s*Тел\./факс", "Тел./факс: {{kp_phone}}"),
    (r"обл\.|адреса", "{{kp_address}}"),
    (r"^\s*_+\s+_+\s*$", "______________ {{kp_short}}"),
    (r"^\s*_+\s*$", "{{kp_name}}"),
]


def identify(name):
    """Имя файла -> имя шаблона программы."""
    name = name.lower()
    for word, document in (("повернення", "act_return"), ("припинення", "du_stop"), ("зміну оплати", "du_price")):
        if word in name:
            return document
    kind = "fop" if "фоп" in name else "fiz" if "фо громадянин" in name else "tov"
    return f"contract_{kind}_{'rep' if 'представник' in name else 'director'}"


def sort_files(paths):
    """-> (что конвертировать, аренда без конвертера, незнакомые файлы)."""
    convert, lease, skipped = {}, {}, []
    for path in paths:
        if path.name.startswith("~$"):
            continue  # служебный файл открытого в Word документа
        name = template_name(path.name)
        if name and name.endswith("_any"):
            for signer in ("director", "rep"):
                lease[name.removesuffix("any") + signer] = path
            continue
        if name and name.startswith("rent_"):  # один оригинал для аренды и субаренды
            for family in ("lease", "sublease"):
                lease[name.replace("rent_", f"{family}_")] = path
            continue
        if name and "_all_" in name:  # один оригинал для ОСББ и юрлиц
            for kind in ("osbb", "tov"):
                lease[name.replace("_all_", f"_{kind}_")] = path
            continue
        if name:
            target = lease
        elif re.search("розміщення|платять", path.name, re.IGNORECASE):
            name, target = identify(path.name), convert
        else:
            skipped.append(path.name)
            continue
        if name in target:
            sys.exit(f"Два файла для одного вида документа: {target[name].name} и {path.name}")
        target[name] = path
    return convert, lease, skipped


def paragraphs(node):
    return list(node.iter(qn("w:p")))


def party_cells(doc):
    """Ячейки реквизитов Стороны-2: те, где вместо IBAN прочерк."""
    return [tc for tc in doc.element.body.iter(qn("w:tc"))
            if any(re.search(r"IBAN:\s*(UA)?\s*_", text_of(p)) for p in paragraphs(tc))]


def contract_requisites(cell):
    tax_done = False
    for p in paragraphs(cell):
        line = text_of(p)
        if re.match(r"\s*(ІПН|Платник)", line):
            if tax_done:
                p.getparent().remove(p)
            else:
                set_text(p, "{{kp_tax_line}}")
                tax_done = True
        elif re.match(r"\s*вул\.", line):
            p.getparent().remove(p)  # адрес уже целиком в предыдущей строке
        else:
            for pattern, new in PARTY_LINES:
                if re.search(pattern, line):
                    set_text(p, new)
                    break


def loop_lines(doc, p, variable):
    """Абзац повторяется для каждой строки, оформление у всех как у образца."""
    set_text(p, "{{line}}")
    for tag, place in (("{%%p for line in %s %%}" % variable, p.addprevious), ("{%p endfor %}", p.addnext)):
        marker = p.makeelement(qn("w:p"), {})
        Paragraph(marker, doc._body).add_run(tag)
        place(marker)


def split_party(p):
    """Название Стороны-2 остаётся жирным, как начало пропуска, а продолжение преамбулы обычным."""
    for r in p.iter(qn("w:r")):
        run = Run(r, None)
        if "{{party_2}}" in run.text:
            before, after = run.text.split("{{party_2}}")
            rest = copy.deepcopy(r)
            r.addnext(rest)
            run.text = before + "{{party_2_name}}"
            Run(rest, None).text = "{{party_2_rest}}" + after
            Run(rest, None).bold = False
            return


def other_requisites(doc, cell):
    """В приложениях реквизиты Стороны-2 целиком зависят от типа КА."""
    lines = [p for p in paragraphs(cell) if text_of(p).strip()]
    signature = lines.pop()
    set_text(signature, "______________ {{kp_short}}")
    row = cell.getparent()
    previous = row.getprevious()
    titled = False
    if previous is not None and previous.tag == qn("w:tr"):
        title = previous.findall(qn("w:tc"))[row.findall(qn("w:tc")).index(cell)]
        named = [p for p in paragraphs(title) if text_of(p).strip()]
        if any("підприємець" in text_of(p) for p in named):
            for p in named[1:]:
                p.getparent().remove(p)
            loop_lines(doc, named[0], "party_2_title")
            titled = True
    keep = [lines[0]] if titled else [lines[0], lines[min(2, len(lines) - 1)]]
    for p in lines:
        if p not in keep:
            p.getparent().remove(p)
    for p, variable in zip(keep, ["party_2_details"] if titled else ["party_2_title", "party_2_details"]):
        loop_lines(doc, p, variable)


def act_table(doc, document):
    cells = {
        "contract": ["n", "config", "qty", "state", "place", "price"],
        "act_return": ["n", "config", "qty", "state", "place"],
        "du_price": ["n", "place", "config", "state", "price"],
    }.get(document)
    if not cells:
        return
    for table in doc.element.body.iter(qn("w:tbl")):
        rows = table.findall(qn("w:tr"))
        if text_of(rows[0]).startswith("№ п/п"):
            texts = ["{{r.%s}}" % key for key in cells]
            if document == "du_price":
                texts[-1] += "{% if r.price %} грн.{% endif %}"
            loop_row(table, rows[1], texts)
            return
    sys.exit("Шаблон изменился: не найдена таблица «№ п/п»")


def signing_choice(doc):
    """Из двух вариантов заключительных пунктов ДУ остаётся один: бумажный или электронный."""
    ps = paragraphs(doc.element.body)
    paper = next(p for p in ps if "двох автентичних примірниках" in text_of(p))
    first = next(p for p in ps if "складена в електронному вигляді" in text_of(p))
    last = next(p for p in ps if "вважається підписаною Сторонами" in text_of(p))
    for target, before, after in ((paper, "{%p if paper %}", "{%p endif %}"),
                                  (first, "{%p if not paper %}", None),
                                  (last, None, "{%p endif %}")):
        for text, place in ((before, target.addprevious), (after, target.addnext)):
            if text:
                marker = target.makeelement(qn("w:p"), {})
                Paragraph(marker, doc._body).add_run(text)
                place(marker)


def round_sizes(doc):
    """Экспорт из Google Docs пишет дробные отступы и поля, а Word и python-docx ждут целые."""
    for tag in ("w:pgSz", "w:pgMar", "w:ind", "w:tab"):
        for element in doc.element.body.iter(qn(tag)):
            for name, value in element.attrib.items():
                if re.fullmatch(r"-?\d+\.\d+", value):
                    element.set(name, str(round(float(value))))


def remove_yellow(doc):
    """Жёлтое в исходнике это пометки для человека, в готовом документе они не нужны."""
    for tag in ("w:highlight", "w:shd"):
        for mark in list(doc.element.body.iter(qn(tag))):
            if mark.get(qn("w:val")) == "yellow" or mark.get(qn("w:fill")) == "FFFF00":
                mark.getparent().remove(mark)


def right_align(doc, p):
    """Дата прижата к правому полю, чтобы длинный месяц не переносил её на новую строку."""
    if put(p, r"\{\{city\w*\}\}(\s+)\{\{(?:contract|act)_date\}\}", "\t"):
        section = doc.sections[0]
        fmt = Paragraph(p, doc._body).paragraph_format
        fmt.tab_stops.clear_all()
        fmt.tab_stops.add_tab_stop(
            section.page_width - section.left_margin - section.right_margin - (fmt.right_indent or 0),
            WD_TAB_ALIGNMENT.RIGHT)


def prepare(src, dst, name):
    """-> найденные в шаблоне наши реквизиты."""
    doc = Document(src)
    contract = name.startswith("contract_")
    document = "contract" if contract else name
    rules = CONTRACT + {"fop": FOP, "fiz": FIZ, "tov": TOV}[name.split("_")[1]] if contract else OTHER[name]
    found = {}
    strip_links(doc)

    cells = party_cells(doc)
    if not cells:
        sys.exit(f"{src.name}: не найдены реквизиты Стороны-2")
    for cell in cells:
        contract_requisites(cell) if contract else other_requisites(doc, cell)

    manager = False  # имя менеджера стоит в той же строке или в следующей
    for p in paragraphs(doc.element.body):
        for pattern, key in COMPANY:
            match = re.search(pattern, text_of(p))
            if match:
                found[key] = match.group(1).strip()
                put(p, pattern, "{{%s}}" % key)
        for pattern, *values in rules:
            put(p, pattern, *values)
        line = text_of(p).strip()
        if "Відповідальний менеджер" in line:
            manager = not put(p, r"менеджер\s*(_+)", " {{manager_name}} {{manager_phone}}")
        elif manager and line:
            put(p, r"^\s*(_+)", "{{manager_name}} {{manager_phone}}")
            manager = False
        right_align(doc, p)
        split_party(p)

    act_table(doc, document)
    if name == "du_price":
        signing_choice(doc)

    remove_yellow(doc)
    doc.save(dst)
    return found


def main(folder):
    from tools.prepare_costs import prepare_costs  # они сами берут отсюда помощников
    from tools.prepare_lease import prepare_lease
    from tools.prepare_service import prepare_service
    from tools.prepare_servitude import prepare_servitude
    from tools.prepare_misc import prepare_misc

    files, lease, skipped = sort_files(sorted(Path(folder).glob("*.docx")))
    if not files and not lease:
        sys.exit("В папке нет знакомых шаблонов .docx")
    found = {}
    for name, path in files.items():
        for key, value in prepare(path, TEMPLATES / f"{name}.docx", name).items():
            found.setdefault(key, value)
        print(f"{name}.docx  <-  {path.name}")
    for name, path in lease.items():
        convert = {"costs": prepare_costs, "service": prepare_service, "servitude": prepare_servitude,
                   "other": prepare_misc}.get(name.split("_")[0], prepare_lease)
        if "_du_minimum_" in name:
            convert = prepare_misc
        company, left = convert(path, TEMPLATES / f"{name}.docx", name)
        for key, value in company.items():
            found.setdefault(key, value)
        print(f"{name}.docx  <-  {path.name}")
        for line in left:
            print(f"  не заполнено: {line[:90]}")
    for name in skipped:
        print(f"пропущен: {name}")
    saved = settings.load()
    if not settings.PATH.exists():
        settings.save(found)
        print(f"Реквизиты из шаблонов записаны в {settings.PATH.name}")
    for key, value in found.items():
        if saved[key] and " ".join(saved[key].split()) != " ".join(value.split()):
            print(f"Внимание: {key} в шаблоне и в настройках различаются; в документ пойдёт из настроек")


if __name__ == "__main__":
    main(sys.argv[1])
