"""Создаёт образцы с вымышленным текстом: templates_docx/demo.docx («нам платять», ФОП)
и templates_docx/demo_lease.docx (договор аренды для любого типа КА).

Настоящие шаблоны в репозиторий не входят. Если они лежат рядом, программа берёт их,
а если нет, то эти образцы.
"""
from pathlib import Path

from docx import Document

PARTY_2 = ("Фізична особа – підприємець {{kp_name}}, РНОКПП {{kp_code}}, дата реєстрації "
           "{{kp_reg_date}}, номер реєстрації {{kp_reg_number}} (далі «Сторона-2»)")


def requisites(doc):
    table = doc.add_table(rows=1, cols=2)
    ours, theirs = table.rows[0].cells
    ours.text = "\n".join([
        "Сторона-1:", "ТОВ «Демо-Компанія»", "{{company_address}}", "ЄДРПОУ: {{company_code}}",
        "IBAN: {{company_iban}}", "ІПН № {{company_vat}}", "email: {{company_email}}",
        "тел. {{company_phone}}", "", "Представник ______________"])
    theirs.text = "\n".join([
        "Сторона-2:", "ФОП {{kp_name}}", "РНОКПП {{kp_code}}", "Адреса: {{kp_address}}",
        "IBAN: {{kp_iban}}", "{{kp_tax}}", "тел. {{kp_phone}}", "email: {{kp_email}}", "",
        "______________ {{kp_short}}"])


def save(doc, name):
    for prop in ("author", "last_modified_by", "title", "subject", "keywords", "comments"):
        setattr(doc.core_properties, prop, "")
    doc.save(Path(__file__).resolve().parent.parent / "templates_docx" / name)


def lease():
    """Стороны подставляются по типу КА, поэтому образец один на всех."""
    doc = Document()
    doc.add_heading("ДЕМОНСТРАЦІЙНИЙ ДОГОВІР ОРЕНДИ №{{contract_number}}", level=1)
    doc.add_paragraph("{{city_top}}, {{contract_date}} р.")
    doc.add_paragraph("Це вигаданий зразок для перевірки програми, він не має юридичної сили.")
    doc.add_paragraph("{{party_2_name}}{{party_2_rest}} (далі «Орендодавець»), та ТОВ «Демо-Компанія» "
                      "(далі «Орендар») в особі директора {{company_director}} уклали цей договір.")
    doc.add_paragraph("Приміщення належить Орендодавцю на підставі {{premises_basis}}.")
    doc.add_paragraph("Орендодавець підтверджує, що {{kp_tax_status}}.")
    doc.add_paragraph("Бухгалтерський облік Орендодавця: {{kp_accountant_name}} {{kp_accountant_phone}}")
    table = doc.add_table(rows=1, cols=2)
    theirs, ours = table.rows[0].cells
    theirs.text = "\n".join(["Орендодавець:", "{{kp_name}}", "IBAN: {{kp_iban}}", "тел. {{kp_phone}}",
                             "email: {{kp_email}}", "", "______________ {{kp_short}}"])
    ours.text = "\n".join(["Орендар:", "ТОВ «Демо-Компанія»", "{{company_address}}", "IBAN: {{company_iban}}",
                           "", "Представник ______________ {{manager_short}}"])
    doc.add_paragraph("Відповідальний менеджер: {{manager_name}} {{manager_phone}}")
    save(doc, "demo_lease.docx")


def main():
    lease()
    doc = Document()
    doc.add_heading("ДЕМОНСТРАЦІЙНИЙ ДОГОВІР №{{contract_number}}", level=1)
    doc.add_paragraph("м. {{city}}, {{contract_date}} року")
    doc.add_paragraph("Це вигаданий зразок для перевірки програми, він не має юридичної сили.")
    doc.add_paragraph("ТОВ «Демо-Компанія» (далі «Сторона-1») в особі директора {{company_director}}, "
                      "та " + PARTY_2 + " уклали цей договір.")
    doc.add_paragraph("Сторона-1 розміщує обладнання, а Сторона-2 надає для нього місце "
                      "на умовах, наведених в акті.")
    requisites(doc)
    doc.add_paragraph("Відповідальний менеджер: {{manager_name}} {{manager_phone}}")

    doc.add_page_break()
    doc.add_heading("АКТ №1 приймання-передачі", level=1)
    doc.add_paragraph("м. {{city}}, {{act_date}} р.")
    doc.add_paragraph("Представник Сторони-1 {{nb_rep}}, довіреність № {{nb_proxy_number}} від "
                      "{{nb_proxy_date}} р., та " + PARTY_2 + " склали цей акт до договору "
                      "№ {{contract_number}} від {{contract_date}} року.")

    table = doc.add_table(rows=4, cols=6)
    table.style = "Table Grid"
    for cell, title in zip(table.rows[0].cells,
                           ["№", "Конфігурація", "Кількість", "Стан", "Місце", "Плата, грн/міс"]):
        cell.text = title
    table.rows[1].cells[0].text = "{%tr for r in rows %}"
    for cell, key in zip(table.rows[2].cells, ["n", "config", "qty", "state", "place", "price"]):
        cell.text = "{{r.%s}}" % key
    table.rows[3].cells[0].text = "{%tr endfor %}"

    doc.add_paragraph("Разом за місяць: {{total}}.")
    requisites(doc)

    save(doc, "demo.docx")


if __name__ == "__main__":
    main()
