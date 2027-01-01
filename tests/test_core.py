import io
import json
import os
import re
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

from docx import Document
from docx.enum.text import WD_COLOR_INDEX

from blankomat import custom
from blankomat.extract import extract
from blankomat.fill import DEMO, DOCUMENTS, LOCAL, SIGNERS, TEMPLATES as TEMPLATE_DIR, FillError, fill, find_template
from blankomat.fields import TYPES
from blankomat.parse import find_registration, merge, parse
from blankomat.settings import KEYS
from blankomat.validate import iban_ok, rnokpp_ok
from blankomat.words import amount_words
from tools.prepare_templates import identify, prepare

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


class Core(unittest.TestCase):
    def test_checksums(self):
        self.assertTrue(iban_ok("UA213223130000026007233566001"))
        self.assertFalse(iban_ok("UA213223130000026007233566002"))
        self.assertTrue(rnokpp_ok("1234567899"))
        self.assertFalse(rnokpp_ok("1234567890"))

    def test_words(self):
        self.assertEqual(amount_words("1"), "одна гривня 00 копійок")
        self.assertEqual(amount_words("2012.02"), "дві тисячі дванадцять гривень 02 копійки")
        self.assertEqual(amount_words("1000021.01"), "один мільйон двадцять одна гривня 01 копійка")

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
        self.assertEqual(list(json.loads(example.read_text(encoding="utf-8"))), KEYS)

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
