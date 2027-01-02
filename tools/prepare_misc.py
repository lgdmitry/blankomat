"""Прочие документы: смена нашего названия, записка о замене почтомата, плата за минимальный период.

Вызывается из prepare_templates.py, что куда подставляется: docs/misc.md.
"""
import copy
import re

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from tools.prepare_costs import SIGNATURES, requisites_title
from tools.prepare_lease import DATE, SIGNATURE_LINE, apply, unfilled
from tools.prepare_service import ANY_DATE, COMPANY, LINES, their_cells
from tools.prepare_template import strip_links, text_of
from tools.prepare_templates import loop_lines, put, remove_yellow, right_align, round_sizes, set_text

# доплата за минимальный период: в жёлтых местах оригинала выбрать одно из двух
ROLES = {
    "lease": {"Суборендар/Орендар": "Орендар", "Орендар/Орендодавець": "Орендодавець",
              "Орендодавець/Орендар": "Орендодавець", "Орендар/Суборендар": "Орендар",
              "суборенди/оренди": "оренди", "оренди/суборенди": "оренди"},
    "sublease": {"Суборендар/Орендар": "Суборендар", "Орендар/Орендодавець": "Орендар",
                 "Орендодавець/Орендар": "Орендар", "Орендар/Суборендар": "Суборендар",
                 "суборенди/оренди": "суборенди", "оренди/суборенди": "суборенди"},
}

RULES = {
    "du_minimum": [
        (r"^\s*ДОДАТКОВА УГОДА №\s*(_+)", "{{doc_number}}"),
        (r"додаткову угоду\s*№\s*(_+)\s*від\s*(%s)" % ANY_DATE, "{{doc_number}}", "{{act_date}}"),
        (r"[Дд]оговору[^№_{]{0,100}№\s*(_+)", "{{contract_number}}"),
        (r"\{\{contract_number\}\}\s*від\s*(%s)" % ANY_DATE, "{{contract_date}}"),
        (r"^\s*від\s+(%s)\s*року\s*$" % ANY_DATE, "{{contract_date}}"),
        (r"^\s*(м\. Київ)", "{{city_top}}"),
        (r"(Товариство з обмеженою відповідальністю\s*«_+»)", "{{kp_name}}"),
        (r"в особі\s+(директора\s*_+)", "{{kp_signer_genitive}}"),
        (r"\b[Зз]а ([а-яіїє]+ \d{4} року)", "{{min_month}}"),
        (r"становить\s+(_+\s*грн\s*\(_+\s*гривень 00 копійок\))", "{{min_amount}}"),
        (r"(\[у тому числі ПДВ[^\]]*без ПДВ\])", "{{vat_part}}"),
        (r"Починаючи з\s+(_+)\s+року", "{{normal_from}}"),
        (r"передбаченому\s+(Договором/Актом.*?необхідне\)\.?)", "{{fee_basis_phrase}}"),
    ],
    "du_rename": [
        (r"^\s*ДОДАТКОВА УГОДА №\s*(_+)", "{{doc_number}}"),
        (r"Договор(?:у|ом)\s*№\s*(_+)\s*від\s*(_+)", "{{contract_number}}", "{{contract_date}}"),
        (r"(м\.\s*_+)(?=\s*[«“])", "{{city_full}}"),
        (r"(%s)" % DATE, "{{act_date}}"),
        (r"Сторона 2:\s*(_+, в особі _+, що діє на підставі _+)", "{{party_2_name}}{{party_2_rest}}"),
        # наши директор, код и адрес берутся из настроек, а не из оригинала
        (r"особі директора ([^_,{]+?), що діє", "{{company_director}}"),
        (r"_\s*/\s*([А-ЯІЇЄ]\.\s?[А-ЯІЇЄ]\.\s?[А-ЯІЇЄ][а-яіїє']+)\s*/", "{{company_director_signature}}"),
        (r"(?:[Іі]дентифікаційн(?:ий|им) код(?:ом)?(?: юридичної особи)?|ЄДРПОУ:)\s*(\d{8})", "{{company_code}}"),
        (r"(\d{5}, м\. Київ, [^,\n]+, \d+)", "{{company_address}}"),
    ],
    "memo_number": [
        (r"^\s*(ПІБ)\s*$", "{{manager_name}}"),
        (r"Поштомат №(\d+) (ЖК \S+)", "{{locker_old}}", "{{locker_place}}"),
        (r"за (ТОВ _+)", "{{kp_title}} "),
        (r"договір\s*№\s*(_+)\s*від\s*(_+\s*202_+)", "{{contract_number}}", "{{contract_date}}"),
        (r"на Поштомат №(\d+)", "{{locker_new}}"),
        (r"^(Дата)\s+підпис\s+(ПІБ ТМ)", "{{act_date}}", "{{manager_short}}"),
    ],
}

# фирменный колонтитул записки
LETTERHEAD = [
    (r"^\s*(\d{5}, м\. Київ, .+?)\s*$", "{{company_address}}"),
    (r"IBAN\s*(UA\d{27})", "{{company_iban}}"),
    (r"ЄДРПОУ\s*(\d{8})", "{{company_code}}"),
    (r"ІПН\s*(\d{12})", "{{company_vat}}"),
    (r"e-?mail:\s*([\w.+-]+@[\w.-]+\w)", "{{company_email}}"),
]


def letterhead(doc):
    for rel in doc.part.rels.values():
        if rel.reltype.endswith("/header"):
            for p in rel.target_part.element.iter(qn("w:p")):
                apply(p, LETTERHEAD)


def addressee(doc):
    """Фамилия директора под строкой «Директору ТОВ …» берётся из настроек."""
    found = False
    for p in doc.element.body.iter(qn("w:p")):
        text = text_of(p).strip()
        if not text:
            continue
        if found:
            put(p, r"^\s*(\S.*?)\s*$", "{{company_director_dative}}")
            return
        found = text.startswith("Директору ")
    raise ValueError("не найдена строка «Директору …»")


def second_party_signature(doc):
    """Колонка «Сторона 2» в оригинале пустая: название, реквизиты и подпись по типу КА."""
    table = list(doc.element.body.iter(qn("w:tbl")))[-1]
    ours, theirs = table.findall(qn("w:tr"))[-1].findall(qn("w:tc"))
    sample = next(r for r in ours.iter(qn("w:r")) if "".join(t.text or "" for t in r.iter(qn("w:t"))).strip())
    # интервалы как в нашей колонке, иначе подписи разъезжаются на две страницы
    empty = copy.deepcopy(next(sample.iterancestors(qn("w:p"))))
    for child in list(empty):
        if child.tag != qn("w:pPr"):
            empty.remove(child)
    # у нас это строки одного абзаца, у КА отдельные: отступы между ними убираются
    for spacing in empty.iter(qn("w:spacing")):
        spacing.attrib.clear()
        spacing.set(qn("w:before"), "0")
        spacing.set(qn("w:after"), "0")
    for p in theirs.findall(qn("w:p")):
        theirs.remove(p)
    paragraphs = [empty, copy.deepcopy(empty), copy.deepcopy(empty)]
    for p in paragraphs:
        theirs.append(p)
        run = Paragraph(p, doc._body).add_run("_")
        if sample.find(qn("w:rPr")) is not None:
            run._r.insert(0, copy.deepcopy(sample.find(qn("w:rPr"))))
    title, details, signature = paragraphs
    set_text(signature, SIGNATURE_LINE.replace("{{kp_short}}", "/{{kp_short}}/"))
    loop_lines(doc, title, "party_2_title")
    loop_lines(doc, details, "party_2_details")


def prepare_misc(src, dst, name):
    """-> (найденные в шаблоне наши реквизиты, прочерки без правила)."""
    doc = Document(src)
    family, _, rest = name.partition("_")
    document = rest if family == "other" else "du_minimum"
    found, left = {}, []
    strip_links(doc)
    round_sizes(doc)
    minimum = document == "du_minimum"
    theirs = their_cells(doc) if minimum else set()
    if minimum:
        for p in list(doc.element.body.iter(qn("w:p"))):
            requisites_title(p)

    for p in list(doc.element.body.iter(qn("w:p"))):
        original = text_of(p).strip()
        if not original:
            continue
        if minimum:
            for both, one in ROLES[family].items():
                apply(p, [("(%s)" % both, one)])
            for pattern, key in COMPANY:
                match = re.search(pattern, text_of(p))
                if match:
                    found[key] = match.group(1).strip()
                    put(p, pattern, "{{%s}}" % key)
        apply(p, RULES[document])
        if minimum:
            apply(p, LINES)
            if next(p.iterancestors(qn("w:tc")), None) in theirs:
                if original == "Директор":
                    set_text(p, "{{kp_signer_position}}")
                elif re.fullmatch(r"_+\s+_+", original):
                    set_text(p, SIGNATURE_LINE)
            apply(p, [(r"(%s)" % DATE, "{{act_date}}")])
        # дата без пробела перед «р.» и «року»
        for field in ("contract_date", "act_date"):
            put(p, r"\{\{%s(\}\})(?=р)" % field, "}} ")
        right_align(doc, p)
        # линия с фамилией нашего директора
        ours = SIGNATURES.search(text_of(p)) or "{{company_director_signature}}" in text_of(p)
        if unfilled(p) and not ours:
            left.append((p, text_of(p).strip()))

    if document == "du_rename":
        second_party_signature(doc)
    if document == "memo_number":
        letterhead(doc)
        addressee(doc)
    remaining = set(doc.element.body.iter(qn("w:p")))
    left = [text for p, text in left if p in remaining and unfilled(p)]
    remove_yellow(doc)
    doc.save(dst)
    return found, left
