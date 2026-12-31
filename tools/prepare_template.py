"""Разовое преобразование исходного шаблона (жёлтые пропуски) в шаблон с {{полями}}.

Запуск:  python tools/prepare_template.py "Шаблон договора.docx" templates_docx/fop_poshtomat.docx

Дальше шаблон можно править прямо в Word: поля вида {{kp_name}} просто текст.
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

PREAMBLE = [
    ("________________________________", "{{kp_name}}"),
    ("________________", "{{kp_code}}"),
    ("__________", "{{kp_reg_date}}"),
    ("____________________", "{{kp_reg_number}}"),
]


def requisites(start, address):
    """Семь абзацев реквизитов Стороны-2; start это номер абзаца с названием."""
    return {
        start: [("___________________", "{{kp_name}}")],
        start + 1: [("_______________", "{{kp_code}}")],
        start + 2: address,
        start + 3: [("___________________________________", "{{kp_iban}}")],
        start + 4: [("ІПН № ____якщо є______. Платник ПДВ? АБО  Платник ЄП __ групи?", "{{kp_tax}}")],
        start + 5: [("_____________________", "{{kp_phone}}")],
        start + 6: [("_________________________", "{{kp_email}}")],
        start + 8: [("____________", "{{kp_short}}")],
    }


# номер абзаца -> [(текст фрагмента в шаблоне, чем заменить)] по порядку
SPEC = {
    0: [("_______", "{{contract_number}}")],
    1: [("____", "{{city}}"), ("_____________", "{{contract_date}} року"), ("2026 року", "")],
    3: PREAMBLE,
    72: [("________", "________")],
    **requisites(74, [("_", " {{kp_address}}"), ("________", "")]),
    92: [("___", "{{city}}")],
    93: [("«____» ___________ 202_  р.", "{{act_date}} р.")],
    95: [("______________", "{{nb_rep}}"), ("___", "{{nb_proxy_number}}"),
         (" від ___р.", " від {{nb_proxy_date}} р.")],
    96: PREAMBLE + [("_________", "{{contract_number}} "), ("“___” __________202_", "{{contract_date}}")],
    110: [("1", "{{r.n}}")],
    111: [("______________", "{{r.config}}")],
    112: [("_____", "{{r.qty}}")],
    113: [("______", "{{r.state}}")],
    114: [("______________", "{{r.place}}")],
    115: [("_____", "{{r.price}}")],
    123: [("_____ (___________________________________)", "{{total}}")],
    145: [("_________", "_________")],
    **requisites(147, [("_________", " {{kp_address}}")]),
}


def unmark(run):
    rpr = run._r.rPr
    if rpr is not None:
        for tag in ("w:highlight", "w:shd"):
            for el in rpr.findall(qn(tag)):
                rpr.remove(el)


def text_of(p):
    return "".join(Run(r, None).text for r in p.iter(qn("w:r")))


def swap(p, pattern, keys, found):
    """Заменяет группы регулярки на {{ключи}}, даже если значение разбито на части."""
    match = re.search(pattern, text_of(p))
    if not match:
        return
    for group in range(len(keys), 0, -1):  # с конца, чтобы позиции не съезжали
        key, (start, end) = keys[group - 1], match.span(group)
        found[key] = match.group(group).strip()
        pos, placed = 0, False
        for r in p.iter(qn("w:r")):
            run = Run(r, None)
            text = run.text
            a, b = max(start - pos, 0), min(end - pos, len(text))
            pos += len(text)
            if a < b:
                run.text = text[:a] + ("" if placed else "{{%s}}" % key) + text[b:]
                placed = True


def depersonalize(doc):
    """Убирает из шаблона наши реквизиты и людей. -> {ключ: что там было}."""
    body, found = doc.element.body, {}
    paragraphs = list(body.iter(qn("w:p")))
    for i, p in enumerate(paragraphs):
        swap(p, r"в особі директора (.+?), який діє", ["company_director"], found)
        if text_of(p).strip().startswith("Відповідальний менеджер"):
            swap(paragraphs[i + 1], r"^\s*(.+?)\s+(\+?[\d ()\-]{7,})\s*$",
                 ["manager_name", "manager_phone"], found)

    for cell in body.iter(qn("w:tc")):
        lines = [p for p in cell.iter(qn("w:p")) if text_of(p).strip()]
        start = next((i for i, p in enumerate(lines) if text_of(p).startswith("ТОВ «")), None)
        if start is None:
            continue  # это не ячейка Стороны-1
        swap(lines[start + 1], r"^\s*(.+?)\s*$", ["company_address"], found)
        for p in lines[start + 2:]:
            for pattern, key in ((r"ЄДРПОУ:\s*(\d+)", "company_code"),
                                 (r"IBAN:\s*(UA\d+)", "company_iban"),
                                 (r"ІПН №\s*(\d+)", "company_vat"),
                                 (r"email\s*:\s*(\S+)", "company_email"),
                                 (r"тел\.\s*(.+?)\s*$", "company_phone")):
                swap(p, pattern, [key], found)

    missing = [k for k in settings.KEYS if not k.startswith("nb_") and k not in found]
    if missing:
        sys.exit(f"Шаблон изменился: не найдено {', '.join(missing)}")

    strip_links(doc)
    return found


def strip_links(doc):
    """Убирает из документа ссылки и имена авторов."""
    body = doc.element.body
    # ссылки mailto: хранят адрес отдельно от видимого текста
    for link in list(body.iter(qn("w:hyperlink"))):
        rel = link.get(qn("r:id"))
        for child in list(link):
            link.addprevious(child)
        link.getparent().remove(link)
        if rel:
            doc.part.drop_rel(rel)

    # имена авторов в свойствах файла
    for name in ("author", "last_modified_by", "title", "subject", "keywords", "comments"):
        setattr(doc.core_properties, name, "")


def set_cell_text(tc, text):
    ts = list(tc.iter(qn("w:t")))
    for t in ts:
        t.text = ""
    if ts:
        ts[0].text = text
    else:
        p = tc.find(qn("w:p"))
        r = p.makeelement(qn("w:r"), {})
        t = r.makeelement(qn("w:t"), {})
        t.text = text
        r.append(t)
        p.append(r)
    # в пустой ячейке оформление записано только у абзаца, переносим его на текст
    for r in tc.iter(qn("w:r")):
        mark = r.getparent().find(f"{qn('w:pPr')}/{qn('w:rPr')}")
        own = r.find(qn("w:rPr"))
        if mark is not None and r.findtext(qn("w:t")) and (own is None or own.find(qn("w:rFonts")) is None):
            if own is not None:
                r.remove(own)
            r.insert(0, copy.deepcopy(mark))


def loop_row(table, row, texts):
    """Таблица акта: одна строка-образец внутри цикла по строкам."""
    for extra in table.findall(qn("w:tr"))[table.findall(qn("w:tr")).index(row) + 1:]:
        table.remove(extra)
    for tc, text in zip(row.findall(qn("w:tc")), texts):
        set_cell_text(tc, text)
    for tag, place in (("{%tr for r in rows %}", row.addprevious), ("{%tr endfor %}", row.addnext)):
        marker = copy.deepcopy(row)
        for i, tc in enumerate(marker.findall(qn("w:tc"))):
            set_cell_text(tc, tag if i == 0 else "")
        place(marker)


def main(src, dst):
    doc = Document(src)
    found = depersonalize(doc)
    if not settings.PATH.exists():
        settings.save(found)
        print(f"Реквизиты из шаблона записаны в {settings.PATH.name}")
    paragraphs = list(doc.element.body.iter(qn("w:p")))
    for index, replacements in SPEC.items():
        runs = [Run(r, None) for r in paragraphs[index].iter(qn("w:r"))]
        pos = 0
        for old, new in replacements:
            while pos < len(runs) and runs[pos].text != old:
                pos += 1
            if pos == len(runs):
                sys.exit(f"Шаблон изменился: в абзаце {index} не найдено {old!r}")
            runs[pos].text = new
            unmark(runs[pos])
            pos += 1

    row = next(paragraphs[110].iterancestors(qn("w:tr")))
    loop_row(row.getparent(), row, [text_of(tc) for tc in row.findall(qn("w:tc"))])

    # Дата в шапке: вместо цепочки табуляций одна, прижимающая дату к правому полю.
    header = Paragraph(paragraphs[1], doc._body)
    tabs = [t for r in paragraphs[1].iter(qn("w:r")) for t in r.findall(qn("w:tab"))]
    for extra in tabs[1:]:
        extra.getparent().remove(extra)
    for r in paragraphs[1].iter(qn("w:r")):
        for t in r.findall(qn("w:t")):
            if t.text and not t.text.strip():
                r.remove(t)  # пробелы после табуляций
    section = doc.sections[0]
    fmt = header.paragraph_format
    fmt.tab_stops.clear_all()
    fmt.tab_stops.add_tab_stop(
        section.page_width - section.left_margin - section.right_margin - (fmt.right_indent or 0),
        WD_TAB_ALIGNMENT.RIGHT)

    # Жёлтым в исходнике помечены только пропуски, в готовом договоре он не нужен.
    for mark in list(doc.element.body.iter(qn("w:highlight"))):
        if mark.get(qn("w:val")) == "yellow":
            mark.getparent().remove(mark)

    doc.save(dst)


if __name__ == "__main__":
    main(*sys.argv[1:3])
