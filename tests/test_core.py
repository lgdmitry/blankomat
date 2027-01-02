import io
import json
import os
import re
import shutil
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from PIL import Image

import app
from blankomat import custom, settings
from blankomat.extract import extract
from blankomat.fill import DEMO, DOCUMENTS, LOCAL, SIGNERS, TEMPLATES as TEMPLATE_DIR, FillError, fill, find_template
from blankomat.fields import TYPES
from blankomat.parse import find_registration, merge, parse
from blankomat.settings import COMPANY_KEYS, MANAGER_KEYS
from blankomat.validate import iban_ok, rnokpp_ok
from blankomat.words import amount_rent, amount_words, places_genitive
from tools.lease_templates import (COSTS as COSTS_FILES, FILES as LEASE_FILES, MISC as MISC_FILES,
                                   SERVICE as SERVICE_FILES,
                                   SERVITUDE as SERVITUDE_FILES, SUBLEASE as SUBLEASE_FILES, template_name)
from tools.prepare_costs import prepare_costs
from tools.prepare_lease import prepare_lease
from tools.prepare_misc import prepare_misc
from tools.prepare_service import prepare_service
from tools.prepare_servitude import prepare_servitude
from tools.prepare_templates import identify, prepare, sort_files

# Настоящие документы в проект не копируем: тест читает их из этой папки, если она есть.
SAMPLES = Path(os.environ.get("BLANKOMAT_SAMPLES", Path.home() / "Documents" / "scans"))


# демо-шаблон есть всегда, настоящий только на рабочей машине
TEMPLATES = [path for path in (DEMO, LOCAL) if path.exists()]


def document_text(data):
    return extract("x.docx", data)[0]


def marked_template():
    """Шаблон с жёлтыми пропусками, один из них разбит на два фрагмента."""
    doc = Document()
    p = doc.add_paragraph("Назва: ")
    for part in ("____", "____"):
        p.add_run(part).font.highlight_color = WD_COLOR_INDEX.YELLOW
    p.add_run(", ЄДРПОУ ")
    p.add_run("00000000").font.highlight_color = WD_COLOR_INDEX.YELLOW
    cell = doc.add_table(rows=1, cols=1).rows[0].cells[0]
    cell.paragraphs[0].add_run("склад").font.highlight_color = WD_COLOR_INDEX.YELLOW
    doc.sections[0].header.paragraphs[0].add_run("№__").font.highlight_color = WD_COLOR_INDEX.YELLOW
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


class Custom(unittest.TestCase):
    MAPPING = [{"kind": "field", "key": "kp_name"}, {"kind": "field", "key": "kp_edrpou"},
               {"kind": "manual", "label": "Об'єкт"}, {"kind": "field", "key": "contract_number"}]

    def test_blanks(self):
        self.assertEqual([b["text"] for b in custom.inspect(marked_template())],
                         ["________", "00000000", "склад", "№__"])

    def test_render_does_not_execute_values_or_keep_sample_data(self):
        data = custom.render(marked_template(), self.MAPPING, {"kp_name": "ТОВ «{{ 7*7 }}»"})
        text = document_text(data)
        self.assertIn("ТОВ «{{ 7*7 }}»", text)
        self.assertIn("ЄДРПОУ ______________", text)  # пример из шаблона не остаётся
        self.assertNotIn("00000000", text)
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            self.assertNotIn("w:highlight", z.read("word/document.xml").decode())

    def test_storage(self):
        with tempfile.TemporaryDirectory() as folder, mock.patch.object(custom, "FOLDER", Path(folder)):
            template_id = custom.save(marked_template(), "Оренда", "tov", self.MAPPING)
            self.assertEqual([t["name"] for t in custom.listing()], ["Оренда"])
            self.assertEqual(custom.load(template_id)[1]["mapping"], self.MAPPING)
            custom.delete(template_id)
            self.assertEqual(custom.listing(), [])
            with self.assertRaises(FillError):
                custom.save(marked_template(), "Чужое поле", "fiz", self.MAPPING)
        with self.assertRaises(FillError):
            custom.load("../settings")

    def test_other_types_leave_unverified_fields_empty(self):
        fields = merge([("a.docx", "text", "ФОП Тест Петро Іванович\nemail: a@example.com")], "tov")
        self.assertEqual(fields["kp_name"]["value"], "")
        self.assertEqual(fields["kp_email"]["value"], "a@example.com")


def underscored(paragraphs, party_lines):
    """Вымышленный рабочий шаблон: пропуски прочерками, реквизиты КА во второй колонке."""
    doc = Document()
    for text in paragraphs:
        doc.add_paragraph(text)
    act = doc.add_table(rows=3, cols=6)
    for cell, title in zip(act.rows[0].cells, ["№ п/п", "Конфігурація", "Кількість", "Стан", "Місце", "Плата"]):
        cell.text = title
    act.rows[1].cells[0].text, act.rows[2].cells[0].text = "1", "2."
    ours, theirs = doc.add_table(rows=1, cols=2).rows[0].cells
    ours.text = "ТОВ «Зразок»\nIBAN: UA000000000000000000000000000"
    theirs.text = party_lines[0]
    for line in party_lines[1:]:
        theirs.add_paragraph(line)
    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out


class Foreign(unittest.TestCase):
    """Чужие значения из документов КА в поля не попадают."""

    def test_change_record_is_not_the_registration(self):
        header = ("Дата та номер запису в Єдиному державному реєстрі юридичних осіб, "
                  "фізичних осіб-підприємців та громадських формувань:\n")
        for number in ("20000010001000000", "2000000010001000000"):  # 17 и 19 цифр
            self.assertIsNone(find_registration(header + f"01.02.2025, {number}"), number)
        first = "2000000000000000000"
        self.assertEqual(find_registration(header + f"01.02.2020, {first}"), ("01.02.2020", first))

    def test_number_before_date(self):
        text = "Реєстраційний номер: 2000000000000000000\nДата реєстрації: 01.02.2020"
        self.assertEqual(find_registration(text), ("01.02.2020", "2000000000000000000"))

    def test_reopened_business(self):
        header = ("Дата та номер запису в Єдиному державному реєстрі юридичних осіб, "
                  "фізичних осіб-підприємців та громадських формувань:\n")
        text = (header + "Дата запису: 01.02.2010\nНомер запису: 20000000000000000\n"
                + header + "Дата запису: 03.04.2020\nНомер запису: 2000000000000000000")
        self.assertEqual(find_registration(text), ("03.04.2020", "2000000000000000000"))

    def test_address_on_the_label_line(self):
        text = "Адреса: Україна, 00000, Київська обл., село Прикладне, вул. Тестова,\nбудинок 1\nСтатус: зареєстровано"
        self.assertEqual(parse(text)["kp_address"][0][0],
                         "Україна, 00000, Київська обл., село Прикладне, вул. Тестова, будинок 1")

    def test_address_is_not_a_record_number(self):
        text = "Місцезнаходження реєстраційної справи\nРеєстраційний номер: 20000000000000000"
        self.assertEqual(parse(text)["kp_address"], [])

    def test_contacts_of_tax_office_and_bank(self):
        tax = parse("ДЕРЖАВНА ПОДАТКОВА СЛУЖБА УКРАЇНИ\nтел.: (044) 000-00-00 a@example.com")
        self.assertEqual((tax["kp_phone"], tax["kp_email"]), ([], []))
        self.assertEqual(parse("help@pb.ua, office@tax.gov.ua")["kp_email"], [])

    def test_individual_documents(self):
        certificate = ("ДОВІДКА ПРО ВНЕСЕННЯ ВІДОМОСТЕЙ ДО ЄДИНОГО ДЕРЖАВНОГО ДЕМОГРАФІЧНОГО РЕЄСТРУ\n"
                       "Прізвище ТЕСТЕНКО\nІм'я ПЕТРО\nПо батькові ІВАНОВИЧ\nМісце проживання\n"
                       "С. ПРИКЛАДНЕ КИЇВСЬКА ОБЛАСТЬ ВУЛ. ТЕСТОВА\nБУД. 1 УКРАЇНА\nДата реєстрації: 01.01.2020\n"
                       "Паспорт громадянина України\n\nНомер 000000000 Дата видачі 02.02.2022\n"
                       "Паспорт громадянина України для виїзду за кордон\nНомер АА000000 Дата видачі 03.03.2023")
        fields = merge([("a.pdf", "text", certificate)], "fiz")
        self.assertEqual([fields[k]["value"] for k in ("kp_name", "kp_address", "kp_passport", "kp_passport_date")],
                         ["Тестенко Петро Іванович", "С. ПРИКЛАДНЕ КИЇВСЬКА ОБЛАСТЬ ВУЛ. ТЕСТОВА БУД. 1",
                          "№ 000000000", "02.02.2022"])
        card = "КАРТКА платника податків\nповідомляє, що ТЕСТЕНКО ПЕТРО ІВАНОВИЧ:\nдата народження 01.01.1970"
        self.assertEqual(merge([("a.jpg", "ocr", card)], "fiz")["kp_name"]["value"], "Тестенко Петро Іванович")
        # адрес помещения и чужие имена из других документов в поля физлица не идут
        other = merge([("b.pdf", "text", "ФОП Чужий Петро Іванович\nМісцезнаходження: м. Київ, вул. Інша, 2")], "fiz")
        self.assertEqual((other["kp_name"]["value"], other["kp_address"]["value"]), ("", ""))

    def test_record_number_and_vat_account(self):
        found = parse("16.11.2016, 1 072 102 0000 0000000\nUA00 899998 0000000000000000000")
        self.assertEqual((found["kp_phone"], found["kp_iban"]), ([], []))


class Prepared(unittest.TestCase):
    VALUES = {"type": "tov", "contract_number": "7/26", "doc_number": "2", "city": "Харків",
              "contract_date": "2026-03-05", "act_date": "2026-11-20", "end_date": "2026-12-15",
              "kp_name": "Товариство «Ромашка»", "kp_short_name": "ТОВ «Ромашка»", "kp_edrpou": "00000000",
              "kp_signer_genitive": "директора Тест Т.Т.", "kp_signer_name": "Тест Петро Іванович",
              "kp_iban": "UA213223130000026007233566001", "kp_vat": "000000000000", "company_iban": "UA-НАШ",
              "rows": [{"config": "A", "qty": "2", "price": "600"}]}

    def convert(self, name, paragraphs, party_lines):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "out.docx"
            prepare(underscored(paragraphs, party_lines), path, name)
            data = fill(dict(self.VALUES, document="contract" if name.startswith("contract") else name), path)
        text = document_text(data)
        self.assertNotIn("{", text)
        return text

    def test_names(self):
        self.assertEqual(identify("директор - ФОП ДОГОВІР і АПП.docx"), "contract_fop_director")
        self.assertEqual(identify("представник - ФО громадянин України ДОГОВІР.docx"), "contract_fiz_rep")
        self.assertEqual(identify("представник ДОГОВІР.docx"), "contract_tov_rep")
        self.assertEqual(identify("АПП повернення Поштоматів.docx"), "act_return")

    def test_lease_names(self):
        names = [template_name(f"{name}.docx") for name in LEASE_FILES]
        self.assertEqual(len(set(names)), 46)
        convert, lease, skipped = sort_files([Path("ДУ про пролонгацію ОРЕНДИ для ТОВ УК ПП АТ (універсальна).docx")])
        self.assertEqual(list(lease), ["lease_du_prolong_tov_director", "lease_du_prolong_tov_rep"])
        self.assertEqual(template_name("Дог оренди ЮО вул. поштомат для ТОВ УК ПП АТ -  Директор (ЕДО) 01.03.25 (1).docx"),
                         "lease_contract_tov_outdoor_director")
        self.assertEqual(template_name("АПП поверн ФО Представник.docx"), "lease_act_return_fiz_rep")
        self.assertEqual(template_name("дог оренди фоп вуличний  поштомат - представник 05.02.2027.docx"),
                         "lease_contract_fop_outdoor_rep")
        self.assertEqual(template_name("Дог суборенди ФО внутрішній поштомат представник 01.03.2025.docx"),
                         "sublease_contract_fiz_indoor_rep")
        names = [template_name(f"{name}.docx") for name in SUBLEASE_FILES]
        self.assertEqual(len(set(names)), 40)
        names = [template_name(f"Копия {name}.docx") for name in COSTS_FILES]
        self.assertEqual(len(set(names)), 24)
        names = [template_name(f"{name}.docx") for name in SERVICE_FILES]
        self.assertEqual(len(set(names)), 18)
        _, names, _ = sort_files([Path(f"{name}.docx") for name in SERVITUDE_FILES])
        self.assertEqual(len(names), 8)  # акты и ДУ идут и ОСББ, и юрлицам
        _, names, _ = sort_files([Path(f"{name}.docx") for name in MISC_FILES])
        self.assertEqual(sorted(names), ["lease_du_minimum_tov_director", "other_memo_number",
                                         "sublease_du_minimum_tov_director"])
        self.assertEqual(template_name("ДУ про зміну найменування ТОВ.docx"), "other_du_rename")
        self.assertIsNone(template_name("Невідомий договір.docx"))

    def test_unknown_files_are_skipped(self):
        convert, lease, skipped = sort_files([Path(name) for name in (
            "директор ДОГОВІР РОЗМІЩЕННЯ ПОШТОМАТІВ.docx", "АПП 1 оренда ФОП - представник.docx",
            "Дог сервітуту.docx", "~$Дог сервітуту.docx")])
        self.assertEqual(list(convert), ["contract_tov_director"])
        self.assertEqual(list(lease), ["lease_act_accept_fop_rep"])
        self.assertEqual(skipped, ["Дог сервітуту.docx"])

    def test_contract(self):
        text = self.convert("contract_tov_director", [
            "ДОГОВІР РОЗМІЩЕННЯ ПОШТОМАТІВ №_______", "м. ____\t\t_____________2026 року",
            "Товариство з обмеженою відповідальністю «________», в особі директора _______, "
            "що діє на підставі Статуту", "Плата складає _____ (___________), в т.ч. ПДВ"],
            ["ТОВ « ________»", "____адреса____", "ЄДРПОУ: ______", "IBAN: UA______", "ІПН № __ якщо є",
             "Платник ЄП __ групи", "_______ _______"])
        for expected in ("№7/26", "м. Харків", "«05» березня 2026 року", "Товариство «Ромашка», в особі директора "
                         "Тест Т.Т., що діє на підставі Статуту", "1 200,00 грн", "ЄДРПОУ: 00000000",
                         "ІПН № 000000000000", "______________ Тест П.І.", "IBAN: UA-НАШ"):
            self.assertIn(expected, text)
        self.assertNotIn("Платник ЄП", text)

    def test_appendix(self):
        text = self.convert("du_stop", [
            "ДОДАТКОВА УГОДА №__", "до Договору № ___ від __.__.202_ року", "м.______ «__» ______ 202_ року",
            "_________, в особоі директора _______, далі іменується «Сторона-2»",
            "з «__» _______ 202_ року припинити"],
            ["________", "РНОКПП: ______", "____, обл.", "IBAN: UA ______", "Директор ______   ______"])
        for expected in ("№2", "№ 7/26 від 05.03.2026 року", "«20» листопада 2026 року", "з «15» грудня 2026 року",
                         "Товариство «Ромашка», в особі директора Тест Т.Т.", "ТОВ «Ромашка»", "ЄДРПОУ: 00000000"):
            self.assertIn(expected, text)

    def test_local_templates(self):
        """Настоящие шаблоны есть только на рабочей машине."""
        for document in DOCUMENTS:
            for kind in TYPES:
                for signer in SIGNERS:
                    path = find_template(document, kind, signer)
                    if path is None or path in (DEMO, LOCAL):
                        continue
                    with self.subTest(path.name, kind=kind):
                        values = dict(self.VALUES, document=document, type=kind, signer=signer)
                        text = document_text(fill(values))
                        self.assertNotIn("{", text)
                        for expected in ("7/26", "Харків", "Ромашка", "UA213223130000026007233566001"):
                            self.assertIn(expected, text)


class Lease(unittest.TestCase):
    VALUES = {"type": "fop", "contract_number": "7/26", "doc_number": "2", "city": "Харків",
              "contract_date": "2026-03-05", "act_date": "2026-11-20", "kp_name": "Тест Петро Іванович",
              "kp_code": "1234567899", "kp_iban": "UA213223130000026007233566001", "vat": "без ПДВ",
              "manager_name": "Менеджер Марія Миколаївна", "nb_proxy_number": "15",
              "nb_proxy_date": "2026-01-10",
              "rows": [{"place": "вул. Тестова, 1", "area": "1", "price": "100"},
                       {"place": "вул. Тестова, 2", "area": "1,5", "price": "50"}]}

    def convert(self, name, build):
        doc = Document()
        build(doc)
        with tempfile.TemporaryDirectory() as folder:
            source, target = Path(folder) / "in.docx", Path(folder) / "out.docx"
            doc.save(source)
            _, left = prepare_lease(source, target, name)
            data = fill(dict(self.VALUES, document=re.match(r"\w*?lease_(\w+?)_(?:fop|fiz|tov)_", name).group(1)), target)
        self.assertEqual(left, [])
        text = document_text(data)
        self.assertNotIn("{", text)
        return text

    def test_requisites_after_the_act_form_are_filled(self):
        def build(doc):
            for line in ("ДОГОВІР №_______", "ФОРМА ЩОМІСЯЧНОГО АКТА", "АКТ наданих послуг №___",
                         "Договір №____ від “___” ______ 202_р.", "___ грн. __ коп.",
                         "КІНЕЦЬ ФОРМИ ЩОМІСЯЧНОГО АКТА", "РНОКПП_______", "Представник______ _____."):
                doc.add_paragraph(line)

        text = self.convert("lease_contract_fop_outdoor_rep", build)
        for expected in ("ДОГОВІР №7/26", "АКТ наданих послуг №___", "Договір №7/26 від «05» березня 2026 р.",
                         "РНОКПП 1234567899", "Представник ______________ Менеджер М.М."):
            self.assertIn(expected, text)
        self.assertNotIn("М.М..", text)

    def test_death_act_witnesses_stay_blank(self):
        def build(doc):
            for line in ("АКТ № 9", "Акт складено представниками Орендаря", "Свідок А.А. ________",
                         "Свідок Б. _ ________"):
                doc.add_paragraph(line)
            doc.add_table(rows=2, cols=2).rows[0].cells[0].text = "№ п/п"

        text = self.convert("lease_act_death_fop_rep", build)
        self.assertEqual(text.count("______________________ ______________________"), 2)
        for unexpected in ("Свідок", "Тест П.І."):
            self.assertNotIn(unexpected, text)

    def test_act(self):
        def build(doc):
            doc.add_paragraph("АКТ №__ ______ __")
            doc.add_paragraph("до договору оренди № _____від “___” _______202_ року")
            doc.add_paragraph("Довіреності № _____ від __.__.202__ року")
            doc.add_paragraph("загальною площею ______ кв.м.")
            table = doc.add_table(rows=3, cols=2)
            for row, texts in zip(table.rows, (("№ п/п", "Приміщення"), ("1", "приклад"), ("2", "приклад"))):
                for cell, value in zip(row.cells, texts):
                    cell.text = value

        text = self.convert("lease_act_return_fop_rep", build)
        for expected in ("АКТ №2", "№ 7/26 від «05» березня 2026 року", "№ 15 від 10.01.2026 року",
                         "площею 2,5 кв.м.", "вул. Тестова, 1, площа 1 (один) м2",
                         "вул. Тестова, 2, площа 1,5 м2"):
            self.assertIn(expected, text)
        self.assertNotIn("приклад", text)

    def test_choice_of_template(self):
        with tempfile.TemporaryDirectory() as folder:
            for name in ("lease_contract_fop_indoor_rep", "lease_act_death_fop_rep", "lease_du_stop_fop_director"):
                doc = Document()
                doc.add_paragraph("{{kp_bank}}" if "du_stop" in name else "{{city_full}}")
                doc.save(Path(folder) / f"{name}.docx")
            with mock.patch("blankomat.fill.TEMPLATES", Path(folder)):
                self.assertIsNotNone(find_template("contract", "fop", "rep", "lease", "indoor"))
                for args in (("contract", "fop", "rep", "lease", "outdoor"), ("contract", "fop", "rep", "lease"),
                             ("contract", "tov", "rep", "lease", "indoor"), ("act_death", "fop", "director", "lease"),
                             ("du_holiday", "fop", "rep"), ("contract", "fop", "rep", "lease", "../x")):
                    self.assertIsNone(find_template(*args), args)
                documents = app.builtin_documents("fop", "lease")
        self.assertEqual(list(documents), ["contract", "act_death", "du_stop"])
        self.assertEqual(list(documents["contract"]["placements"]), ["indoor"])
        self.assertEqual(list(documents["act_death"]["signers"]), ["rep"])
        # спрашивается только то, что есть в шаблоне
        self.assertEqual(list(documents["du_stop"]["fields"]), ["kp_bank"])
        self.assertEqual(documents["contract"]["fields"], {})

    def test_demo_without_real_templates(self):
        with tempfile.TemporaryDirectory() as folder:
            shutil.copy(TEMPLATE_DIR / "demo_lease.docx", folder)
            with mock.patch("blankomat.fill.TEMPLATES", Path(folder)):
                self.assertEqual(list(app.builtin_documents("fiz", "lease")), ["contract"])
                for kind in ("fop", "fiz", "tov"):  # с ОСББ аренды не бывает
                    text = document_text(fill(dict(self.VALUES, type=kind, family="lease", placement="indoor")))
                    self.assertIn("ОРЕНДИ №7/26", text)
                    self.assertNotIn("{", text)

    def test_manager_signs_as_representative(self):
        def build(doc):
            for line in ("в особі представника _______, що діє", "Представник______ _____.",
                         "Відповідальний менеджер_______", "Директор ______ Іван ТЕСТ"):
                doc.add_paragraph(line)

        self.VALUES = dict(self.VALUES, nb_rep="Менеджер Марії Миколаївни", manager_phone="000")
        text = self.convert("lease_contract_fop_indoor_rep", build)
        for expected in ("представника Менеджер Марії Миколаївни,", "Представник ______________ Менеджер М.М.",
                         "менеджер Менеджер Марія Миколаївна 000"):
            self.assertIn(expected, text)

    def test_individual(self):
        def build(doc):
            doc.add_paragraph("м. Київ")
            doc.add_paragraph("Фізична особа — громадянин України _______, паспорт серія ___ № _______, "
                              "виданий _______, реєстраційний номер облікової картки платника податків ______, "
                              "яка зареєстрована за адресою: _______, далі")
            doc.add_paragraph("складає 150 (сто п’ятдесят) гривень 00 коп.")
            doc.add_paragraph("ФОРМА ЩОМІСЯЧНОГО АКТА")
            doc.add_paragraph("РНОКПП Орендодавця")
            doc.add_paragraph("КІНЕЦЬ ФОРМИ")
            # заголовок и адрес в разных строках таблицы, между ними колонка компании
            table = doc.add_table(rows=2, cols=2)
            table.rows[0].cells[0].text = "Фізична особа – громадянин України _______"
            table.rows[0].cells[1].text = "ТОВ «Зразок»"
            table.rows[1].cells[0].text = "__________"
            table.rows[1].cells[0].add_paragraph("в АТ «______»")

        self.VALUES = dict(self.VALUES, type="fiz", city="с. Прикладне", kp_passport="серія ХХ № 000000",
                           kp_passport_issuer="Тестовим РВ", kp_address="вул. Пробна, 3", kp_bank="АТ «Банк»")
        text = self.convert("lease_contract_fiz_outdoor_rep", build)
        for expected in ("с. Прикладне", "України Тест Петро Іванович, паспорт серія ХХ № 000000, виданий Тестовим РВ,",
                         "податків 1234567899, яка зареєстрована за адресою: вул. Пробна, 3, далі",
                         "складає 150 (сто п'ятдесят) гривень 00 коп.\n", "РНОКПП 1234567899", "вул. Пробна, 3", "в АТ «Банк»"):
            self.assertIn(expected, text)
        self.assertNotIn("м. с.", text)
        self.assertNotIn("АТ «АТ", text)
        self.assertEqual(text.count("Тест Петро Іванович"), 2)  # в реквизитах под именем идёт адрес

    def test_legal_entity(self):
        def build(doc):
            for line in ("Товариство з обмеженою відповідальністю «_____», в особі директора _____, що діє на "
                         "підставі Статуту, далі іменується «Орендодавець»",
                         "ТОВ «Зразок», в особі директора Нашого Н.Н., що діє на підставі Статуту, «Орендар»",
                         "Товариство з обмеженою відповідальністю", "«__________»", "Код за ЄДРПОУ _______",
                         "Юр.Адреса_______,_______ обл.,", "м. _______, вул. _______, буд. __",
                         "Директор __________ ________", "Директор __________ Іван ТЕСТ", "ТОВ «_______»", "________",
                         "Директор", "________ ____._____. ______"):
                doc.add_paragraph(line)
            doc.add_paragraph("ФОРМА ЩОМІСЯЧНОГО АКТА")
            doc.add_paragraph("Код ЄДРПОУ Орендодавця")
            doc.add_paragraph("КІНЕЦЬ ФОРМИ")

        self.VALUES = dict(self.VALUES, type="tov", kp_name="Приватне підприємство «Ромашка»",
                           kp_short_name="ПП «Ромашка»", kp_edrpou="00000000", kp_address="м. Тестів, вул. Пробна, 3",
                           kp_signer_position="Керівник", kp_signer_name="Тест Петро Іванович",
                           kp_signer_genitive="керівника Теста П.І.", kp_signer_basis="Наказу",
                           company_director="Нашого Н.Н.")
        text = self.convert("lease_contract_tov_outdoor_director", build)
        for expected in ("Приватне підприємство «Ромашка», в особі керівника Теста П.І., що діє на підставі Наказу",
                         "Нашого Н.Н., що діє на підставі Статуту", "ЄДРПОУ 00000000",
                         "Юр. адреса: м. Тестів, вул. Пробна, 3", "Керівник ______________ Тест П.І.",
                         "Директор __________ Іван ТЕСТ", "ПП «Ромашка»\nм. Тестів, вул. Пробна, 3"):
            self.assertIn(expected, text)
        self.assertNotIn("Товариство з обмеженою", text)
        self.assertIn("Керівник\n______________ Тест П.І.", text)
        self.assertNotIn("РНОКПП", text)

    def test_city(self):
        def build(doc):
            doc.add_paragraph("м. ______")

        for city, expected in (("Харків", "м. Харків"), ("смт Прикладне", "смт Прикладне"), ("Сміла", "м. Сміла")):
            self.VALUES = dict(self.VALUES, city=city)
            self.assertEqual(self.convert("lease_du_stop_fop_rep", build).strip(), expected)

    def test_sublease_roles(self):
        """В субаренде КА это «Орендар», а мы «Суборендар»."""
        def build(doc):
            for line in ("Товариство з обмеженою відповідальністю «_____», в особі директора _____, що діє на "
                         "підставі Статуту, далі іменується «Орендар»",
                         "ТОВ «Зразок», в особі  директора Нашого Н.Н., що діє на підставі Статуту, «Суборендар»",
                         "Орендар підтверджує, що має статус платника податку. Червоний текст видалити.",
                         "ФОРМА ЩОМІСЯЧНОГО АКТА", "Код ЄДРПОУ Орендаря", "КІНЕЦЬ ФОРМИ",
                         "Товариство з обмеженою відповідальністю", "«__________»",
                         "______, м. _____, вул._____________, буд. ____", "р/р UA213223130000026007233566001",
                         "Тел. 000-00-00", "Директор", "____________"):
                doc.add_paragraph(line)

        self.VALUES = dict(self.VALUES, type="tov", kp_name="Приватне підприємство «Ромашка»", kp_edrpou="00000000",
                           kp_short_name="ПП «Ромашка»", kp_address="м. Тестів", kp_signer_name="Тест Петро Іванович",
                           kp_signer_genitive="керівника Теста П.І.", kp_tax_status="є платником єдиного податку",
                           company_director="Нового Директора", company_iban="UA-НАШ", company_phone="111")
        text = self.convert("sublease_contract_tov_outdoor_director", build)
        for expected in ("«Ромашка», в особі керівника Теста П.І.", "Нового Директора", "є платником єдиного податку",
                         "ЄДРПОУ 00000000", "р/р UA-НАШ", "Тел. 111", "«Ромашка»\nм. Тестів",
                         "Директор\n______________ Тест П.І."):
            self.assertIn(expected, text)
        self.assertNotIn("Нашого", text)

    def test_suspend(self):
        def build(doc):
            for line in ("м. Київ\t\t«___» _______ 202_ року",
                         "уклали цю додаткову угоду № _ від __ ______ 202_ року до Договору суборенди "
                         "нежитлового приміщення № _____ від __ ______ 202_ року",
                         "За період з 01 грудня 2025 року по 31 травня 2026 року плата не нараховується.",
                         "Суборендна плата за червень 2026 року становить 3 500,00 грн (три тисячі п'ятсот гривень "
                         "00 копійок), у тому числі ПДВ.",
                         "виникли починаючи з 01 грудня 2025 року.", "ФОП", "«_______»", "email: _____",
                         "_________", "ФОП", "_______ _________"):
                doc.add_paragraph(line)

        self.VALUES = dict(self.VALUES, suspend_from="2027-01-01", suspend_to="2027-03-31",
                           resume_month="квітень 2027 року", resume_amount="1200,5", vat="без ПДВ")
        text = self.convert("sublease_du_suspend_fop_director", build)
        for expected in ("м. Харків", "угоду № 2 від «20» листопада 2026 року", "№ 7/26 від «05» березня 2026 року",
                         "з 01 січня 2027 року по 31 березня 2027 року", "за квітень 2027 року становить 1 200,50 грн "
                         "(одна тисяча двісті гривень 50 копійок), без ПДВ.", "починаючи з 01 січня 2027 року",
                         "______________ Тест П.І."):
            self.assertIn(expected, text)
        self.assertEqual(text.count("Тест Петро Іванович"), 1)  # пустая линия в подписи остаётся пустой

    def test_prolong_and_network_act(self):
        def prolong(doc):
            for line in ("продовжити дію Договору до «___» _________ 20__ року, викласти п. ____ Договору:",
                         "«___. Договір набирає чинності і діє до «___» ________202_ р.", "«___. Договір набирає чинності",
                         "Кількість пролонгацій обмежена __ (__________) пролонгаціями."):
                doc.add_paragraph(line)

        self.VALUES = dict(self.VALUES, prolong_to="2027-12-31", prolong_clause="9.1", prolong_count="3 (трьома)")
        text = self.convert("sublease_du_prolong_fop_director", prolong)
        for expected in ("до «31» грудня 2027 року", "п. 9.1 Договору", "«9.1. Договір набирає",
                         "обмежена 3 (трьома)"):
            self.assertIn(expected, text)

        def network(doc):
            doc.add_paragraph("АКТ №1")
            table = doc.add_table(rows=3, cols=7)
            table.rows[0].cells[0].text = "№ п/п"

        self.VALUES = dict(self.VALUES, rows=[{"place": "вул. Тестова, 1", "basis": "Договір №5", "term": "2027"},
                                              {"place": "вул. Тестова, 2"}])
        text = self.convert("sublease_act_network_tov_rep", network)
        for expected in ("АКТ №2", "Договір №5", "Діє до 2027", "укладений між", "Діє до ___________"):
            self.assertIn(expected, text)

    def test_network_is_sublease_only(self):
        with tempfile.TemporaryDirectory() as folder:
            doc = Document()
            doc.add_paragraph("{{vat_included}}")
            for name in ("sublease_contract_tov_network_rep", "sublease_du_suspend_tov_director",
                         "lease_contract_tov_indoor_rep"):
                doc.save(Path(folder) / f"{name}.docx")
            with mock.patch("blankomat.fill.TEMPLATES", Path(folder)):
                self.assertIsNotNone(find_template("contract", "tov", "rep", "sublease", "network"))
                self.assertIsNone(find_template("contract", "tov", "rep", "lease", "network"))
                documents = app.builtin_documents("tov", "sublease")
        self.assertEqual(list(documents["contract"]["placements"]), ["network"])
        self.assertEqual(list(documents["du_suspend"]["fields"]), ["vat"])

    def test_local_templates(self):
        """Настоящие шаблоны есть только на рабочей машине."""
        for path in sorted(TEMPLATE_DIR.glob("*lease_*.docx")):
            if path.stem == "demo_lease":
                continue
            with self.subTest(path.name):
                document, kind = re.match(r"\w*?lease_(\w+?)_(fop|fiz|tov)_", path.stem).groups()
                text = document_text(fill(dict(self.VALUES, document=document, type=kind), path))
                self.assertNotIn("{", text)
                self.assertIn("7/26", text)


class Costs(unittest.TestCase):
    VALUES = {"type": "osbb", "family": "costs", "contract_number": "7/26", "doc_number": "2", "city": "Харків",
              "contract_date": "2026-03-05", "act_date": "2026-11-20", "vat": "з ПДВ",
              "kp_name": "Об’єднання співвласників багатоквартирного будинку «Ромашка»",
              "kp_short_name": "ОСББ «Ромашка»", "kp_edrpou": "00000000", "kp_address": "м. Тестів, вул. Лугова, 1",
              "kp_iban": "UA213223130000026007233566001", "kp_signer_position": "Голова правління",
              "kp_signer_name": "Тест Петро Іванович", "kp_signer_genitive": "голови правління Теста П.І.",
              "kp_tax_status": "має статус неприбуткової організації",
              "rows": [{"place": "вул. Тестова, 1", "config": "МІНІ", "spot": "під’їзд 1", "price": "100"},
                       {"place": "вул. Тестова, 2", "price": "50,5"}]}

    def convert(self, name, build, **values):
        doc = Document()
        build(doc)
        with tempfile.TemporaryDirectory() as folder:
            source, target = Path(folder) / "in.docx", Path(folder) / "out.docx"
            doc.save(source)
            _, left = prepare_costs(source, target, name)
            document = re.match(r"costs_(\w+?)_osbb_", name).group(1)
            data = fill(dict(self.VALUES, document=document, **values), target)
        self.assertEqual(left, [])
        text = document_text(data)
        self.assertNotIn("{", text)
        return text

    def test_contract_parties(self):
        def build(doc):
            for line in ("Договір № ____", "м. _______\t\t«___» _______ 202_ р.",
                         "Товариство з обмеженою відповідальністю, (надалі – Оператор) в особі представника ____, що "
                         "діє на підставі Довіреності № ____ від ________ року, та",
                         "Об’єднання співвласників багатоквартирного будинку \"______\", (надалі - Установа) "
                         "в особі ________ ______, що діє на підставі статуту",
                         "7.2. Установа має статус вказати платником яких податків є Установа",
                         "Установа:", "ОСББ «________»", "ЄДРПОУ: ______", "р/р: _______", "Голова Правління",
                         "___________ /______/"):
                doc.add_paragraph(line)

        text = self.convert("costs_contract_osbb_indoor_rep", build, nb_proxy_number="15",
                            nb_proxy_date="2026-01-10")
        for expected in ("Договір № 7/26", "м. Харків", "«05» березня 2026 р.", "Довіреності № 15 від 10.01.2026 року",
                         "будинку «Ромашка», (надалі - Установа) в особі голови правління Теста П.І., що діє",
                         "Установа має статус неприбуткової організації.", "ОСББ «Ромашка»", "ЄДРПОУ: 00000000",
                         "р/р: UA213223130000026007233566001", "______________ /Тест П.І./"):
            self.assertIn(expected, text)

    def test_territories_and_total(self):
        def build(doc):
            doc.add_paragraph("Сторони дійшли згоди змінити (збільшити/зменшити ) кількість Територій та "
                              "включити/виключити у таблицю/з таблиці наступну інформацію:")
            table = doc.add_table(rows=2, cols=5)
            table.rows[0].cells[0].text = "№ п/п"
            doc.add_paragraph("«3. Загальний щомісячний розмір відшкодування витрат складає: ______ грн. ___ коп. "
                              "з урахуванням та сплатою або без урахування та сплати ПДВ.»")

        text = self.convert("costs_du_territory_osbb_director", build, price_change="зменшити", vat="без ПДВ")
        for expected in ("згоди зменшити кількість", "та виключити з таблиці наступну", "вул. Тестова, 2",
                         "50,5 грн.", "складає: 150 грн. 50 коп. без урахування та сплати ПДВ."):
            self.assertIn(expected, text)

    def test_stop_keeps_the_last_day_separate(self):
        def build(doc):
            doc.add_paragraph("Сторони дійшли згоди з «___» _______ 202_ року припинити дію Договору. Останнім "
                              "днем строку дії Договору є «___» _______ 202_ року.")

        text = self.convert("costs_du_stop_osbb_director", build, end_date="2027-03-07", last_day="2027-03-05")
        self.assertIn("з «07» березня 2027 року припинити", text)
        self.assertIn("є «05» березня 2027 року", text)

    def test_only_for_osbb(self):
        with tempfile.TemporaryDirectory() as folder:
            doc = Document()
            doc.add_paragraph("{{territory_action}} {{vat_phrase}}")
            for name in ("costs_du_territory_osbb_director", "costs_contract_osbb_outdoor_edo",
                         "costs_contract_osbb_outdoor_director", "du_stop", "lease_du_stop_fop_director"):
                doc.save(Path(folder) / f"{name}.docx")
            with mock.patch("blankomat.fill.TEMPLATES", Path(folder)):
                self.assertIsNone(find_template("du_stop", "osbb", "director"))
                self.assertIsNone(find_template("du_stop", "osbb", "director", "lease"))
                self.assertIsNone(find_template("du_stop", "fop", "edo"))
                self.assertIsNone(find_template("du_territory", "fop", "director", "costs"))
                documents = app.builtin_documents("osbb", "costs")
        self.assertEqual(list(documents["du_territory"]["fields"]), ["vat", "price_change"])
        self.assertEqual(documents["contract"]["signers"],
                         {"director": "директор (на папері)", "edo": "директор (ЕДО)"})
        self.assertEqual(documents["du_territory"]["signers"], {"director": "директор"})

    def test_local_templates(self):
        """Настоящие шаблоны есть только на рабочей машине."""
        for path in sorted(TEMPLATE_DIR.glob("costs_*.docx")):
            with self.subTest(path.name):
                document = re.match(r"costs_(\w+?)_osbb_", path.stem).group(1)
                text = document_text(fill(dict(self.VALUES, document=document), path))
                self.assertNotIn("{", text)
                self.assertIn("7/26", text)
                self.assertIn("Тест П.І.", text)


class Service(unittest.TestCase):
    VALUES = {"type": "tov", "family": "service", "contract_number": "7/26", "doc_number": "2", "city": "Харків",
              "contract_date": "2026-03-05", "act_date": "2026-11-20", "vat": "з ПДВ",
              "kp_name": "Приватне підприємство «Ромашка»", "kp_short_name": "ПП «Ромашка»",
              "kp_edrpou": "00000000", "kp_address": "м. Тестів, вул. Лугова, 1",
              "kp_iban": "UA213223130000026007233566001", "kp_signer_name": "Тест Петро Іванович",
              "kp_signer_genitive": "директора Теста П.І.", "kp_tax_payer": "платником єдиного податку",
              "rows": [{"place": "вул. Тестова, 1", "config": "МІНІ", "spot": "під’їзд 1", "price": "100"},
                       {"place": "вул. Тестова, 2", "price": "200"}]}

    def convert(self, name, build, **values):
        doc = Document()
        build(doc)
        with tempfile.TemporaryDirectory() as folder:
            source, target = Path(folder) / "in.docx", Path(folder) / "out.docx"
            doc.save(source)
            _, left = prepare_service(source, target, name)
            document = re.match(r"service_(\w+?)_tov_", name).group(1)
            data = fill(dict(self.VALUES, document=document, **values), target)
        self.assertEqual(left, [])
        text = document_text(data)
        self.assertNotIn("{", text)
        return text

    def test_contract_and_monthly_form(self):
        def build(doc):
            for line in ("ДОГОВІР № ______", "ВИКОНАВЕЦЬ: Товариство з обмеженою відповідальністю “______”, в особі "
                         "директора ______, що діє на підставі Статуту",
                         "ЗАМОВНИК: нас, в особі представника ______, що діє на підставі Довіреності № 1/1-2020 від "
                         "01.01.2020 року",
                         "2.1. Виконавець є (зазначити платником якого саме податку є КА).",
                         "ФОРМА ЩОМІСЯЧНОГО АКТА", "АКТ наданих послуг №_______ від “____”__________ 202_р.",
                         "Договір: №______ від “___” ___________ 202_р.", "КІНЕЦЬ ФОРМИ ЩОМІСЯЧНОГО АКТА"):
                doc.add_paragraph(line)
            left, right = doc.add_table(rows=1, cols=2).rows[0].cells
            left.text = "ТОВ «_______»"
            for line in ("_____, м. ______, вул. _______, буд. ____ ЄДРПОУ ______", "р/р UA ______", "Директор",
                         "______________"):
                left.add_paragraph(line)
            right.text = "Представник"
            right.add_paragraph("______________")

        text = self.convert("service_contract_tov_rep", build, nb_proxy_number="15", nb_proxy_date="2026-01-10",
                            manager_name="Менеджер Марія Миколаївна")
        for expected in ("ДОГОВІР № 7/26", "«Ромашка», в особі директора Теста П.І.",
                         "Довіреності № 15 від 10.01.2026 року", "є платником єдиного податку.",
                         "АКТ наданих послуг №_______ від “____”", "Договір: №7/26 від «05» березня 2026",
                         "вул. Лугова, 1 ЄДРПОУ 00000000", "р/р UA213223130000026007233566001",
                         "Директор\n______________ Тест П.І.", "______________ Менеджер М.М."):
            self.assertIn(expected, text)
        self.assertNotIn("01.01.2020", text)  # старая доверенность из оригинала

    def test_places_and_total(self):
        def build(doc):
            table = doc.add_table(rows=2, cols=5)
            table.rows[0].cells[0].text = "№ п/п"
            table.rows[0].cells[4].text = "Плата (зі сплатою або без сплати ПДВ)"
            doc.add_paragraph("2. Загальний розмір плати за послуги з утримання ___ (____) Місць складає ______    "
                              "(_______) гривень ____ коп. без сплати або зі сплатою ПДВ.")

        text = self.convert("service_act_start_tov_director", build)
        for expected in ("Плата (зі сплатою ПДВ)", "вул. Тестова, 2", "200 грн.",
                         "утримання 2 (двох) Місць складає 300 (триста) гривень 00 коп. зі сплатою ПДВ."):
            self.assertIn(expected, text)

    def test_month_after_the_pause(self):
        def build(doc):
            doc.add_paragraph("Починаючи з липня місяця і в подальшому, плата складає 3 500,00 грн (три тисячі), "
                              "у томи числі ПДВ.")

        text = self.convert("service_du_suspend_tov_director", build, resume_month="грудень 2026 року",
                            place_amount="700")
        self.assertIn("Починаючи з січня місяця", text)
        self.assertIn("складає 700,00 грн (сімсот гривень 00 копійок), у тому числі ПДВ.", text)
        self.assertIn("з __________ місяця", self.convert("service_du_suspend_tov_director", build))

    def test_places_in_words(self):
        for n, expected in ((1, "1 (одного) Місця"), (2, "2 (двох) Місць"), (11, "11 (одинадцяти) Місць"),
                            (21, "21 (двадцяти одного) Місця"), (100, "100 (ста) Місць")):
            self.assertEqual(places_genitive(n), expected)

    def test_only_for_companies(self):
        with tempfile.TemporaryDirectory() as folder:
            doc = Document()
            doc.add_paragraph("{{vat_paid}}")
            for name in ("service_contract_tov_director", "service_contract_tov_edo", "service_act_start_tov_rep"):
                doc.save(Path(folder) / f"{name}.docx")
            with mock.patch("blankomat.fill.TEMPLATES", Path(folder)):
                self.assertIsNone(find_template("contract", "fop", "director", "service"))
                documents = app.builtin_documents("tov", "service")
        self.assertEqual(documents["contract"]["placements"], {})
        self.assertEqual(list(documents["contract"]["signers"]), ["director", "edo"])
        self.assertEqual(list(documents["act_start"]["fields"]), ["vat"])

    def test_local_templates(self):
        """Настоящие шаблоны есть только на рабочей машине."""
        for path in sorted(TEMPLATE_DIR.glob("service_*.docx")):
            with self.subTest(path.name):
                document = re.match(r"service_(\w+?)_tov_", path.stem).group(1)
                text = document_text(fill(dict(self.VALUES, document=document), path))
                self.assertNotIn("{", text)
                self.assertIn("7/26", text)
                self.assertIn("Тест П.І.", text)


class Servitude(unittest.TestCase):
    VALUES = {"type": "osbb", "family": "servitude", "contract_number": "7/26", "doc_number": "2", "city": "Харків",
              "contract_date": "2026-03-05", "act_date": "2026-11-20",
              "kp_name": "Об’єднання співвласників багатоквартирного будинку «Ромашка»",
              "kp_short_name": "ОСББ «Ромашка»", "kp_edrpou": "00000000", "kp_address": "м. Тестів, вул. Лугова, 1",
              "kp_iban": "UA213223130000026007233566001", "kp_signer_name": "Тест Петро Іванович",
              "kp_signer_position": "Голова правління", "kp_signer_genitive": "голови правління Теста П.І.",
              "property_number": "123", "property_date": "2025-12-01",
              "rows": [{"place": "вул. Тестова, 1", "area": "1", "config": "МІНІ", "spot": "під’їзд 1"},
                       {"place": "вул. Тестова, 2", "area": "1,5", "state": "Є подряпини."}]}

    def convert(self, name, build):
        doc = Document()
        build(doc)
        with tempfile.TemporaryDirectory() as folder:
            source, target = Path(folder) / "in.docx", Path(folder) / "out.docx"
            doc.save(source)
            _, left = prepare_servitude(source, target, name)
            document = re.match(r"servitude_(\w+?)_(?:osbb|tov)_", name).group(1)
            data = fill(dict(self.VALUES, document=document), target)
        self.assertEqual(left, [])
        text = document_text(data)
        self.assertNotIn("{", text)
        return text

    def test_contract(self):
        def build(doc):
            for line in ("ДОГОВІР №_____\nпро встановлення сервітуту", "м. ______\t«__» ______ 202_ р.",
                         "Товариство з обмеженою відповідальністю  «______», далі – “Власник”, в особі Директора "
                         "______, що діє на підставі Статуту",
                         "Майно належить на підставі витягу з реєстру речових прав №___ від __.__._____р."):
                doc.add_paragraph(line)
            cell = doc.add_table(rows=1, cols=1).rows[0].cells[0]
            cell.text = "ТОВ «______»"
            for line in ("Р/р UA________", "Директор", "_______________ /___.__. ______ /"):
                cell.add_paragraph(line)

        text = self.convert("servitude_contract_tov_director", build)
        for expected in ("ДОГОВІР №7/26", "«05» березня 2026 р.", "«Ромашка», далі – “Власник”, в особі голови",
                         "прав №123 від 01.12.2025 р.", "Р/р UA213223130000026007233566001",
                         "Голова правління\n______________ /Тест П.І./"):
            self.assertIn(expected, text)

    def test_return_of_places(self):
        def build(doc):
            doc.add_paragraph("Користувач повертає Майно загальною площею ______ кв.м.")
            table = doc.add_table(rows=2, cols=3)
            table.rows[0].cells[0].text = "№ п/п"

        text = self.convert("servitude_act_end_osbb_director", build)
        for expected in ("площею 2,5 кв.м.", "вул. Тестова, 1, площа 1 (один) м2",
                         "Без пошкоджень. У доброму стані.", "Є подряпини."):
            self.assertIn(expected, text)

    def test_kinds(self):
        with tempfile.TemporaryDirectory() as folder:
            doc = Document()
            doc.add_paragraph("текст")
            for kind in ("osbb", "tov", "fop"):
                doc.save(Path(folder) / f"servitude_du_stop_{kind}_director.docx")
            with mock.patch("blankomat.fill.TEMPLATES", Path(folder)):
                self.assertIsNotNone(find_template("du_stop", "osbb", "director", "servitude"))
                self.assertIsNotNone(find_template("du_stop", "tov", "director", "servitude"))
                self.assertIsNone(find_template("du_stop", "fop", "director", "servitude"))

    def test_local_templates(self):
        """Настоящие шаблоны есть только на рабочей машине."""
        for path in sorted(TEMPLATE_DIR.glob("servitude_*.docx")):
            with self.subTest(path.name):
                document, kind = re.match(r"servitude_(\w+?)_(osbb|tov)_", path.stem).groups()
                text = document_text(fill(dict(self.VALUES, document=document, type=kind), path))
                self.assertNotIn("{", text)
                self.assertIn("7/26", text)
                self.assertIn("Тест П.І.", text)


class Misc(unittest.TestCase):
    VALUES = {"type": "tov", "signer": "director", "contract_number": "7/26", "doc_number": "2", "city": "Харків",
              "contract_date": "2026-03-05", "act_date": "2026-11-20", "kp_name": "Товариство «Ромашка»",
              "kp_short_name": "ТОВ «Ромашка»", "kp_signer_name": "Тест Петро Іванович",
              "kp_signer_genitive": "директора Теста П.І.", "company_code": "00000000",
              "company_address": "01001, м. Тестів, вул. Лугова, 1", "manager_name": "Менеджер Марія Миколаївна",
              "company_director": "Нового Петра Петровича", "company_director_dative": "Новому Петру Петровичу",
              "company_director_signature": "П.П. Новий"}

    def convert(self, name, lines, **values):
        doc = Document()
        for line in lines:
            doc.add_paragraph(line)
        if name == "other_du_rename":
            cells = doc.add_table(rows=2, cols=2).rows[1].cells
            cells[0].text = "____________________ /І.І. Старий/"
        with tempfile.TemporaryDirectory() as folder:
            source, target = Path(folder) / "in.docx", Path(folder) / "out.docx"
            doc.save(source)
            _, left = prepare_misc(source, target, name)
            family = name.split("_")[0]
            document = name.removeprefix("other_") if family == "other" else "du_minimum"
            data = fill(dict(self.VALUES, family=family, document=document, **values), target)
        self.assertEqual(left, [])
        text = document_text(data)
        self.assertNotIn("{", text)
        return text

    def test_minimum_period(self):
        lines = ["ДОДАТКОВА УГОДА № _",
                 "до  Договору суборенди/оренди нежитлового приміщення № ______",
                 "За грудень 2026 року щомісячна плата становить ______ грн (______ гривень 00 копійок) "
                 "[у тому числі ПДВ 20% — ______ грн / без ПДВ].",
                 "Починаючи з ______ року плата в розмірі, передбаченому Договором/Актом приймання-передачі "
                 "нежитлового приміщення №__ від ______ (зазначити  необхідне)."]
        text = self.convert("sublease_du_minimum_tov_director", lines, min_month="січень 2027 року",
                            min_amount="300", vat="з ПДВ", normal_from="2027-02-01",
                            fee_basis="Актом приймання-передачі", premises_act="5", premises_act_date="2026-03-04")
        for expected in ("Договору суборенди нежитлового приміщення № 7/26", "За січень 2027 року",
                         "300,00 грн (триста гривень 00 копійок) у тому числі ПДВ 20% — 50,00 грн",
                         "з 01 лютого 2027 року", "приміщення №5 від 04.03.2026."):
            self.assertIn(expected, text)
        text = self.convert("lease_du_minimum_tov_director", lines)
        self.assertIn("Договору оренди", text)
        self.assertIn("[у тому числі ПДВ 20% — _________ грн / без ПДВ]", text)  # ставку не угадываем

    def test_rename(self):
        lines = ["ДОДАТКОВА УГОДА № ___\nдо Договору № ___ від ___ року\nм. ______ \t«___» ______ 2026 року",
                 "Сторона 1: Товариство, ідентифікаційний код юридичної особи 11111111, місцезнаходження: "
                 "02002, м. Київ, вул. Стара, 2, в особі директора Старого Івана Івановича, що діє на підставі Статуту",
                 "Сторона 2: ______, в особі ______, що діє на підставі ______, разом – «Сторони»"]
        text = self.convert("other_du_rename", lines)
        for expected in ("Договору № 7/26 від «05» березня 2026 року", "особи 00000000",
                         "01001, м. Тестів, вул. Лугова, 1", "Сторона 2: Товариство «Ромашка», в особі директора",
                         "ТОВ «Ромашка»", "______________ /Тест П.І./",
                         "директора Нового Петра Петровича", "/П.П. Новий/"):
            self.assertIn(expected, text)
        for old in ("11111111", "Старого", "Старий"):
            self.assertNotIn(old, text)

    def test_memo(self):
        lines = ["Директору ТОВ «Тест»", "Старому Івану Івановичу", "ПІБ", "Поштомат №1 ЖК Alpha закріплений за ТОВ _______договір № ______ від ______202__ року – "
                 "був замінений на Поштомат №2.", "Дата \t\tпідпис\t\tПІБ ТМ"]
        text = self.convert("other_memo_number", lines, type="fop", kp_name="Тест Петро Іванович",
                            locker_old="111", locker_place="ЖК Тест", locker_new="222")
        for expected in ("Менеджер Марія Миколаївна", "Поштомат №111 ЖК Тест", "за ФОП Тест П.І. договір",
                         "на Поштомат №222", "«20» листопада 2026", "Менеджер М.М.", "Новому Петру Петровичу"):
            self.assertIn(expected, text)
        self.assertNotIn("Старому", text)

    def test_other_family(self):
        with tempfile.TemporaryDirectory() as folder:
            Document().save(Path(folder) / "other_memo_number.docx")
            with mock.patch("blankomat.fill.TEMPLATES", Path(folder)):
                for kind in ("fop", "fiz", "tov", "osbb"):
                    self.assertIsNotNone(find_template("memo_number", kind, "director", "other"))
                self.assertIsNone(find_template("memo_number", "tov", "rep", "other"))

    def test_local_templates(self):
        """Настоящие шаблоны есть только на рабочей машине."""
        for path in sorted([*TEMPLATE_DIR.glob("other_*.docx"), *TEMPLATE_DIR.glob("*_du_minimum_*.docx")]):
            with self.subTest(path.name):
                family = path.stem.split("_")[0]
                document = path.stem.removeprefix("other_") if family == "other" else "du_minimum"
                text = document_text(fill(dict(self.VALUES, family=family, document=document), path))
                self.assertNotIn("{", text)
                self.assertIn("7/26", text)


class Core(unittest.TestCase):
    def test_empty_files_are_skipped(self):
        def blank(form):
            out = io.BytesIO()
            Image.new("RGB", (200, 280), "white").save(out, form)
            return out.getvalue()

        # чистый лист не доходит до Tesseract
        with mock.patch("blankomat.extract.ocr", side_effect=AssertionError("OCR не нужен")):
            for name, data in (("a.pdf", blank("PDF")), ("b.png", blank("PNG")), ("c.pdf", b""), ("d.jpg", b"")):
                self.assertEqual(extract(name, data), ("", "empty"), name)

    def test_checksums(self):
        self.assertTrue(iban_ok("UA213223130000026007233566001"))
        self.assertFalse(iban_ok("UA213223130000026007233566002"))
        self.assertTrue(rnokpp_ok("1234567899"))
        self.assertFalse(rnokpp_ok("1234567890"))

    def test_words(self):
        self.assertEqual(amount_words("1"), "одна гривня 00 копійок")
        self.assertEqual(amount_words("2012.02"), "дві тисячі дванадцять гривень 02 копійки")
        self.assertEqual(amount_words("1000021.01"), "один мільйон двадцять одна гривня 01 копійка")
        self.assertEqual(amount_rent("300"), "300 (триста) гривень 00 коп.")
        self.assertEqual(amount_rent("1001.5"), "1 001 (одна тисяча одна) гривня 50 коп.")

    def test_changes_are_not_registration_and_old_phone_is_skipped(self):
        found = parse(
            "Назва запису: Державна реєстрація змін до відомостей про фізичну особу\n"
            "Дата та час запису: 01.02.2025 10:00:00\nНомер запису: 1000000000000000001\n"
            "Попереднє значення:\nТелефон 1: +38(099)-000-00-01\n"
            "Актуальне значення:\nТелефон 1: +38(066)-000-00-02\n"
        )
        self.assertEqual(found["kp_reg_date"], [])
        self.assertEqual([v for v, _ in found["kp_phone"]], ["+38 (066) 000-00-02"])

    def test_garbled_screenshot(self):
        found = parse("ІВАМ ШША213223130000026007233566001\nРНОКПП 123456 7899\n")
        self.assertEqual(found["kp_iban"], [("UA213223130000026007233566001", 3)])
        self.assertEqual(found["kp_code"][0][0], "1234567899")

    def test_address_on_several_lines(self):
        full = "Україна, 00000, Тестова обл., місто Тест, вулиця Зразкова, будинок 5, квартира 15"
        for lines in (
            "Україна, 00000, Тестова обл., місто Тест,\nвулиця Зразкова, будинок 5,\nквартира 15",
            "Україна, 00000, Тестова обл., місто Тест,\nвулиця Зразкова, будинок 5\n, квартира 15",
            "Україна, 00000, Тестова обл., місто\nТест, вулиця Зразкова, будинок 5, квартира\n15",
            "Україна,\n00000, Тестова обл., місто Тест, вулиця Зразкова,\nбудинок 5, квартира 15",
        ):
            for after in ("Місце провадження господарської діяльності;\nм.Тест", "IBAN UA00", "Стор. 2 з 3"):
                with self.subTest(lines=lines, after=after):
                    found = parse(f"Податкова адреса:\n{lines}\n{after}")["kp_address"]
                    self.assertEqual([v.replace(" ,", ",") for v, _ in found], [full])

    def test_registration(self):
        found = parse(
            "Дата та номер запису в Єдиному державному реєстрі про проведення державної "
            "реєстрації фізичної особи-підприємця:\n02.04.2021, 2 000 000 0000 000001\n"
        )
        self.assertEqual(found["kp_reg_date"][0][0], "02.04.2021")
        self.assertEqual(found["kp_reg_number"][0][0], "20000000000000001")

    def test_registration_other_labels(self):
        expected = ("02.04.2021", "2000000000000000001")
        for text in (
            "Дата та номер запису в Єдиному державному реєстрі юридичних осіб, фізичних осіб\x02підприємців "
            "та громадських формувань:\n02.04.2021, 2000000000000000001",
            "Дата та номер запису в Єдиному державному реєстрі юридичних осіб, фізичних осіб-\nпідприємців та "
            "громадських формувань:\n02.04.2021, 2000000000000000001",
            "Дата реєстрації:\n02.04.2021\nРеєстраційний номер:\n2000000000000000001",
            "Дата державної реєстрації: 02.04.2021\nНомер державної реєстрації: 2000000000000000001",
        ):
            with self.subTest(text=text):
                self.assertEqual(find_registration(text), expected)
        for text in (
            "Дата реєстрації: 02.04.2021\nРеєстраційний номер: 1234567899",
            "Дата реєстрації: 02.04.2021\nРеєстраційний номер платника єдиного внеску: 10000000000000",
        ):
            with self.subTest(text=text):
                self.assertIsNone(find_registration(text))

    def test_fill(self):
        values = {
            "kp_name": "Тест Петро Іванович <&>", "contract_number": "7/26", "city": "Харків",
            "contract_date": "2026-12-30",
            "rows": [{"config": "A", "qty": "2", "price": "600"}, {"config": "B", "price": "0,50"}],
        }
        for template in TEMPLATES:
            with self.subTest(template=template.name):
                data = fill(values, template)
                text = document_text(data)
                self.assertNotIn("{{", text)
                self.assertNotIn("{%", text)
                for expected in ("Тест Петро Іванович <&>", "№7/26", "«30» грудня 2026 року",
                                 "1 200,50 грн (одна тисяча двісті гривень 50 копійок)", "Тест П.І."):
                    self.assertIn(expected, text)
                with zipfile.ZipFile(io.BytesIO(data)) as z:
                    self.assertNotIn('w:val="yellow"', z.read("word/document.xml").decode())

    def test_company_fields(self):
        values = {"company_director": "Директора Д.Д.", "manager_name": "Менеджер М.М.",
                  "company_code": "00000000"}
        for template in TEMPLATES:
            with self.subTest(template=template.name):
                text = document_text(fill(values, template))
                self.assertIn("в особі директора Директора Д.Д.,", text)
                self.assertIn("Менеджер М.М.", text)
                self.assertEqual(text.count("ЄДРПОУ: 00000000"), 2)

    def test_templates_have_no_private_data(self):
        for template in sorted(TEMPLATE_DIR.glob("*.docx")):
            with self.subTest(template=template.name), zipfile.ZipFile(template) as z:
                xml = "".join(z.read(n).decode("utf-8") for n in z.namelist() if n.endswith((".xml", ".rels")))
                plain = re.sub(r"<[^>]+>", "", xml)
                self.assertNotIn("mailto:", xml)
                for pattern in (r"UA\d{27}", r"[\w.]+@[\w-]+\.ua", r"ЄДРПОУ:\s*\d",
                                r"\b0\d{2}[ -]?\d{3}[ -]?\d{2}[ -]?\d{2}\b"):
                    self.assertNotRegex(plain, pattern)
                self.assertNotRegex(xml, r"<(dc:creator|cp:lastModifiedBy)>[^<]")

    def test_settings_example(self):
        example = Path(__file__).resolve().parent.parent / "settings.json.example"
        data = json.loads(example.read_text(encoding="utf-8"))
        self.assertEqual(list(data), COMPANY_KEYS + ["managers"])
        self.assertEqual(list(data["managers"][0]), MANAGER_KEYS)

    def test_settings_managers(self):
        with tempfile.TemporaryDirectory() as folder, mock.patch.object(settings, "PATH", Path(folder) / "s.json"):
            self.assertEqual(settings.load()["managers"], [])
            # старый файл с одним менеджером
            settings.PATH.write_text('{"company_code": "1", "manager_name": "Тест Т.", "nb_rep": "Тест"}',
                                     encoding="utf-8")
            loaded = settings.load()
            self.assertEqual(loaded["company_code"], "1")
            self.assertEqual([(m["manager_name"], m["nb_rep"]) for m in loaded["managers"]], [("Тест Т.", "Тест")])
            # пустая запись не сохраняется
            loaded["managers"] += [{"manager_name": " Другий Д. "}, {"manager_name": ""}]
            settings.save(loaded)
            self.assertEqual([m["manager_name"] for m in settings.load()["managers"]], ["Тест Т.", "Другий Д."])

    def test_bad_price(self):
        with self.assertRaises(FillError):
            fill({"rows": [{"price": "abc"}]})

    @unittest.skipUnless(SAMPLES.is_dir(), "нет папки с примерами")
    def test_samples(self):
        documents = []
        for path in sorted(SAMPLES.iterdir()):
            if path.name != "Шаблон договора.docx" and path.suffix.lower() in {".pdf", ".docx", ".jpg"}:
                text, method = extract(path.name, path.read_bytes())
                documents.append((path.name, method, text))
        fields = merge(documents)
        for key, field in fields.items():
            print(f"  {key}: {field['value']!r} <- {field['source'][:25]} {field['warnings']}")
            for alt in field["alternatives"]:
                print(f"      ещё: {alt['value']!r}")
        for key in ("kp_name", "kp_code", "kp_address", "kp_iban", "kp_tax", "kp_phone", "kp_email"):
            self.assertTrue(fields[key]["value"], key)
        self.assertTrue(iban_ok(fields["kp_iban"]["value"]))
        self.assertTrue(rnokpp_ok(fields["kp_code"]["value"]))
        for name, _, text in documents:
            if re.search(r"реєстрація\s+змін", text, re.I):
                with self.subTest(name):
                    self.assertIsNone(find_registration(text))


if __name__ == "__main__":
    unittest.main()
