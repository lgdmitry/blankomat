"""Текст документов -> поля договора.

Каждый найденный вариант получает оценку: 3 найден по явной подписи,
2 по косвенному признаку, 1 угадан. Из всех документов берётся лучший.
"""
import re

from .fields import TYPES
from .validate import iban_ok, rnokpp_ok

WORD = r"[А-ЯІЇЄҐ][А-ЯІЇЄҐа-яіїєґ'’ʼ\-]+"
NAME = rf"({WORD}[ \t]+{WORD}[ \t]+{WORD})"
NAME_PATTERNS = [
    (rf"(?i:фізична особа\s*[-–—]\s*підприємець)[ \t]*\n\s*{NAME}", 3),
    (rf"по батькові[^\n]*:[ \t]*\n\s*{NAME}", 3),
    (rf"(?:ФОП|(?i:фізична особа\s*[-–—]\s*підприємець))[ \t]+{NAME}", 2),
    (rf"^[ \t]*({WORD}[ \t]+{WORD}[ \t]+{WORD}(?i:ович|йович|евич|євич|ич|івна|ївна|овна))[ \t]*$", 1),
]
# перед цифрами любые 1-4 заглавные буквы: распознавание искажает «UA»
IBAN = r"(?<![A-Za-zА-ЯІЇЄа-яіїє])[A-ZА-ЯІЇЄ]{1,4}[ \t]?(?:\d[ \t]?){27}(?<![ \t])(?!\d)"
PHONE = r"(?<![\d+])(?:\+?38)?[ \-]?\(?0\d{2}\)?[ \-]?\d{3}[ \-]?\d{2}[ \-]?\d{2}(?!\d)"
EMAIL = r"[A-Za-z0-9_.+\-]+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)+"
ADDRESS_HINT = r"^україна\b|\d{5}|обл\b|обл\.|місто|\bм\.|вул|\bс\.|смт|просп|пров\."
# адрес переносится на следующие строки: по каким признакам строка его продолжает
ADDRESS_PART = (r"^\d{5}\b|\b(?:вул|буд|кв|корп|оф|м|с)\.|\b(?:вулиця|будинок|квартира|корпус|офіс|місто|село|"
                r"селище|смт|проспект|просп|провулок|пров|бульвар|площа|шосе|район|р-н|область|обл)\b")
ADDRESS_OPEN = (r"(?:,|\b(?:м|с|вул|буд|кв|обл|просп|пров)\.|"
                r"\b(?:місто|село|смт|вулиця|проспект|провулок|будинок|квартира|офіс))$")
# а это уже другой пункт документа
ADDRESS_END = (r"[:@]|адрес|місцезнаходж|провадження|господар|пошти|\bтел|рнокпп|єдрпоу|\bіпн\b|iban|"
               r"\bUA\d|\bмфо\b|банку?\b|\bдата\b")
ADDRESS_LINES = 4

ADDRESS_LABELS = [
    (r"податкова адреса", 3),
    (r"місцезнаходження(?!\s*/)", 2),
    (r"місце проживання(?!\s*\))", 2),
    (r"^\s*(?:юридична |поштова )?адреса\s*:", 2),
]


def title_name(name):
    def cap(word):
        return "-".join(p[:1].upper() + p[1:].lower() for p in word.split("-"))
    return " ".join(cap(w) for w in name.split())


def short_name(name):
    """Петренко Марія Іванівна -> Петренко М.І."""
    parts = name.split()
    if len(parts) < 2:
        return name
    return f"{parts[0]} " + "".join(p[0] + "." for p in parts[1:3])


def format_phone(raw):
    d = re.sub(r"\D", "", raw)[-10:]
    return f"+38 ({d[:3]}) {d[3:6]}-{d[6:8]}-{d[8:]}"


def drop_old_values(text):
    """В выписке ЄДР об изменениях берём только «Актуальне значення»."""
    return re.sub(r"Попереднє значення:.*?(?=Актуальне значення:)", "", text, flags=re.S)


def find_address(text):
    lines = [l.strip() for l in text.split("\n") if l.strip()]
    for i, line in enumerate(lines):
        for label, score in ADDRESS_LABELS:
            m = re.search(label, line, re.I)
            if not m:
                continue
            after_colon = line[m.end():].partition(":")[2].strip()
            candidates = [after_colon] + lines[i + 1:i + 4]
            for j, value in enumerate(candidates):
                if not re.search(ADDRESS_HINT, value, re.I) or "господарювання" in value or "пошти" in value:
                    continue
                for more in lines[i + j + 1:i + j + ADDRESS_LINES]:
                    open_end = re.search(ADDRESS_OPEN, value, re.I)
                    if re.search(ADDRESS_END, more, re.I) or not (open_end or re.search(ADDRESS_PART, more, re.I)):
                        break
                    value += " " + more
                yield re.sub(r"\s+", " ", value).strip(" ;"), score
                break


def find_registration(text):
    """Дата и номер именно первой регистрации, а не регистрации изменений."""
    number = r"(\d(?:[ \t]?\d){14,24})"
    date = r"(\d{2}\.\d{2}\.\d{4})"
    # заголовок без уточнения, о какой записи речь; в PDF вместо дефиса бывает служебный символ
    registry = (r"Дата\s+та\s+номер\s+запису\s+в\s+Єдиному\s+державному\s+реєстрі\s+юридичних\s+осіб,\s*"
                r"фізичних\s+осіб\W{0,5}підприємців\s+та\s+громадських\s+формувань\s*:")
    # раздельные подписи берём только парой и рядом друг с другом
    pairs = [(r"Дата\s+реєстрації", r"Реєстраційний\s+номер"),
             (r"Дата\s+державної\s+реєстрації", r"Номер\s+державної\s+реєстрації")]
    patterns = [
        rf"{registry}\s*{date}\s*,\s*{number}",
        *(rf"{d}\s*:\s*{date}.{{0,200}}?{n}\s*:\s*{number}" for d, n in pairs),
        rf"Дата та номер запису[^:]*?про проведення\s+державної\s+реєстрації(?!\s+змін)[^:]*:\s*{date}[,;\s]+(?:№\s*)?{number}",
        rf"Назва запису:\s*Державна\s+реєстрація\s+фізичної\s+особи.*?Дата та час запису:\s*{date}[\d: \t]*\s+Номер запису:\s*{number}",
    ]
    for pattern in patterns:
        m = re.search(pattern, text, re.I | re.S)
        if m:
            return m.group(1), re.sub(r"\s", "", m.group(2))
    return None


def parse(text):
    """-> {поле: [(значение, оценка), ...]} для одного документа."""
    found = {key: [] for key in TYPES["fop"]["fields"]}
    text = drop_old_values(text.replace("\u00a0", " "))

    for pattern, score in NAME_PATTERNS:
        for m in re.finditer(pattern, text, re.M):
            found["kp_name"].append((title_name(m.group(1)), score))

    for m in re.finditer(IBAN, text):
        iban = "UA" + re.sub(r"\D", "", m.group(0))
        found["kp_iban"].append((iban, 3 if iban_ok(iban) else 1))
    rest = re.sub(IBAN, " ", text)  # чтобы цифры счёта не приняли за код или телефон

    for m in re.finditer(r"(?<![\d+])\d{10}(?!\d)", rest):
        code = m.group(0)
        labelled = re.search(r"РНОКПП|облікової картки|реєстраційний номер",
                             rest[max(0, m.start() - 250):m.start()], re.I)
        if rnokpp_ok(code) and (labelled or code[0] != "0"):
            found["kp_code"].append((code, 3 if labelled else 2))

    # после явной подписи код принимаем и с пробелом внутри
    for m in re.finditer(r"(?:РНОКПП|облікової картки платника податків)[^\d\n]{0,40}((?:\d[ ]?){9}\d)(?![ ]?\d)", rest):
        code = m.group(1).replace(" ", "")
        if rnokpp_ok(code):
            found["kp_code"].append((code, 3))

    for address, score in find_address(text):
        found["kp_address"].append((address, score))

    for m in re.finditer(PHONE, rest):
        found["kp_phone"].append((format_phone(m.group(0)), 2))
    for m in re.finditer(EMAIL, rest):
        found["kp_email"].append((m.group(0).lower(), 2))

    m = re.search(r"(?<![\d.])([1-4])\s+груп[аи]\b", text)
    if m:
        found["kp_tax"].append((f"Платник ЄП {m.group(1)} групи", 3))

    registration = find_registration(text)
    if registration:
        found["kp_reg_date"].append((registration[0], 3))
        found["kp_reg_number"].append((registration[1], 3))
    return found


def merge(documents, kind="fop"):
    """documents: [(имя файла, 'text'|'ocr', текст)] -> {поле: описание для формы}."""
    fields, auto = TYPES[kind]["fields"], TYPES[kind]["auto"]
    pool = {key: [] for key in fields}
    for filename, method, text in documents:
        for key, values in parse(text).items():
            # при равной оценке текстовый слой надёжнее распознавания
            if key in auto:
                pool[key] += [(score, method == "text", value, filename) for value, score in values]

    photos = {filename for filename, method, _ in documents if method == "ocr"}
    result = {}
    for key, label in fields.items():
        options, seen = [], set()
        for score, _, value, filename in sorted(pool[key], key=lambda c: (c[0], c[1]), reverse=True):
            norm = re.sub(r"[\W_]", "", value).lower()
            if norm not in seen:
                seen.add(norm)
                options.append({"value": value, "source": filename, "score": score})
        best = options[0] if options else None
        if best and best["source"] not in photos:
            # на фото «і» и «ї» часто путаются, это не расхождение с текстом из PDF или DOCX
            def fold(o):
                return o["value"].lower().replace("ї", "і")
            options = [o for o in options
                       if o is best or o["source"] not in photos or fold(o) != fold(best)]
        warnings = []
        if key not in auto:
            warnings.append("Для этого типа пока не распознаётся, впишите вручную")
        elif not best:
            warnings.append("Не найдено в документах, впишите вручную или запросите у КА")
        else:
            # догадки со слабой оценкой не считаем расхождением
            options = [o for o in options if o["score"] > 1 or o is best]
            if len(options) > 1:
                warnings.append("В документах несколько разных значений, проверьте")
        if best and best["source"] in photos and key in ("kp_name", "kp_address", "kp_email"):
            warnings.append("Распознано с фото: сверьте по буквам, проверить автоматически нечем")
        result[key] = {
            "label": label,
            "value": best["value"] if best else "",
            "source": best["source"] if best else "",
            "alternatives": options[1:],
            "warnings": warnings,
        }
    return result


def check(values):
    """Проверки перед формированием договора (и для формы)."""
    warnings = {}
    if values.get("kp_iban") and not iban_ok(values["kp_iban"]):
        warnings["kp_iban"] = "IBAN не проходит проверку контрольной суммы: есть ошибка в цифрах"
    if values.get("kp_code") and not rnokpp_ok(values["kp_code"]):
        warnings["kp_code"] = "РНОКПП не проходит проверку контрольной цифры"
    if values.get("kp_edrpou") and not re.fullmatch(r"\d{8}", values["kp_edrpou"]):
        warnings["kp_edrpou"] = "ЄДРПОУ состоит из 8 цифр"
    if values.get("kp_reg_date") and not re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", values["kp_reg_date"]):
        warnings["kp_reg_date"] = "Дата пишется так: 02.04.2021"
    if values.get("kp_reg_number") and not re.fullmatch(r"\d{15,25}", re.sub(r"\s", "", values["kp_reg_number"])):
        warnings["kp_reg_number"] = "Номер записи состоит только из цифр, их 15 и больше"
    return warnings
