import io
import json
import os
import re
import unittest
import zipfile
from pathlib import Path

from blankomat.extract import extract
from blankomat.fill import DEMO, LOCAL, FillError, fill
from blankomat.parse import merge, parse
from blankomat.settings import KEYS
from blankomat.validate import iban_ok, rnokpp_ok
from blankomat.words import amount_words

# Настоящие документы в проект не копируем: тест читает их из этой папки, если она есть.
SAMPLES = Path(os.environ.get("BLANKOMAT_SAMPLES", Path.home() / "Documents" / "scans"))


# демо-шаблон есть всегда, настоящий только на рабочей машине
TEMPLATES = [path for path in (DEMO, LOCAL) if path.exists()]


def document_text(data):
    return extract("x.docx", data)[0]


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

    def test_registration(self):
        found = parse(
            "Дата та номер запису в Єдиному державному реєстрі про проведення державної "
            "реєстрації фізичної особи-підприємця:\n02.04.2021, 2 000 000 0000 000001\n"
        )
        self.assertEqual(found["kp_reg_date"][0][0], "02.04.2021")
        self.assertEqual(found["kp_reg_number"][0][0], "20000000000000001")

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
        for template in TEMPLATES:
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
        self.assertEqual(fields["kp_reg_date"]["value"], "")


if __name__ == "__main__":
    unittest.main()
