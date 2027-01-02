"""Заполнение шаблона договора."""
import io
import re
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

from docxtpl import DocxTemplate

from .fields import COMPANIES, TYPES
from .parse import short_name
from .settings import KEYS as SETTING_KEYS
from .words import amount_full, amount_rent, integer_words, places_genitive, split_amount

TEMPLATES = Path(__file__).resolve().parent.parent / "templates_docx"
DEMO = TEMPLATES / "demo.docx"
LOCAL = TEMPLATES / "fop_poshtomat.docx"  # настоящий договор, в репозиторий не входит
MONTHS = ["січня", "лютого", "березня", "квітня", "травня", "червня", "липня",
          "серпня", "вересня", "жовтня", "листопада", "грудня"]
MONTH_NAMES = ["січень", "лютий", "березень", "квітень", "травень", "червень", "липень",
               "серпень", "вересень", "жовтень", "листопад", "грудень"]

# виды документов и что писать в имени готового файла
DOCUMENTS = {
    "contract": ("Договір поштоматів", "Договір"),
    "act_return": ("Акт повернення поштоматів", "Акт повернення"),
    "du_stop": ("ДУ: припинення договору", "ДУ припинення"),
    "du_price": ("ДУ: зміна плати", "ДУ зміна плати"),
}
# аренда: контрагент сдаёт нам место под почтомат
LEASE_DOCUMENTS = {
    "contract": ("Договір оренди", "Договір оренди"),
    "act_accept": ("Акт приймання-передачі", "Акт приймання"),
    "act_grace": ("Акт приймання з пільговими місяцями (1 грн)", "Акт приймання 1 грн"),
    "act_return": ("Акт повернення приміщення", "Акт повернення"),
    "act_death": ("Акт повернення: смерть орендодавця", "Акт повернення"),
    "du_stop": ("ДУ: припинення договору", "ДУ припинення"),
    "du_price": ("ДУ: зміна орендної плати", "ДУ зміна плати"),
    "du_holiday": ("ДУ: орендні канікули", "ДУ канікули"),
    "du_prolong": ("ДУ: пролонгація договору", "ДУ пролонгація"),
    "du_minimum": ("ДУ: плата за мінімальний період", "ДУ мін. період"),
}
# субаренда: то же, но КА сам арендует помещение
SUBLEASE_DOCUMENTS = {
    "contract": ("Договір суборенди", "Договір суборенди"),
    "act_accept": LEASE_DOCUMENTS["act_accept"],
    "act_network": ("Акт приймання-передачі (Мережа)", "Акт приймання"),
    "act_grace": LEASE_DOCUMENTS["act_grace"],
    "act_return": LEASE_DOCUMENTS["act_return"],
    "du_stop": LEASE_DOCUMENTS["du_stop"],
    "du_price": LEASE_DOCUMENTS["du_price"],
    "du_holiday": ("ДУ: орендні канікули", "ДУ канікули"),
    "du_suspend": ("ДУ: призупинення оплати та нова плата", "ДУ призупинення"),
    "du_prolong": LEASE_DOCUMENTS["du_prolong"],
    "du_minimum": LEASE_DOCUMENTS["du_minimum"],
}
# участие в расходах дома: мы «Оператор», платим ОСББ или ЖБК
COSTS_DOCUMENTS = {
    "contract": ("Договір участі у витратах", "Договір участі"),
    "act_start": ("Акт введення в експлуатацію", "Акт введення"),
    "act_end": ("Акт про завершення експлуатації", "Акт завершення"),
    "act_keys": ("Акт приймання-передачі ключів", "Акт ключів"),
    "du_keys": ("ДУ: ключі", "ДУ ключі"),
    "du_price": ("ДУ: зміна розміру відшкодування", "ДУ зміна відшкодування"),
    "du_territory": ("ДУ: зміна кількості територій", "ДУ території"),
    "du_holiday": ("ДУ: канікули (тимчасова плата)", "ДУ канікули"),
    "du_stop": LEASE_DOCUMENTS["du_stop"],
    "du_suspend": SUBLEASE_DOCUMENTS["du_suspend"],
    "du_suspend_prior": ("ДУ: призупинення (відносини до укладення угоди)", "ДУ призупинення"),
}
# содержание мест размещения: мы «Замовник», платим управляющей компании
SERVICE_DOCUMENTS = {
    "contract": ("Договір про послуги з утримання", "Договір утримання"),
    "act_start": ("Акт-опис місць розміщення", "Акт-опис"),
    "act_end": ("Акт про завершення надання послуг", "Акт завершення"),
    "act_keys": COSTS_DOCUMENTS["act_keys"],
    "du_keys": COSTS_DOCUMENTS["du_keys"],
    "du_price": ("ДУ: зміна плати за утримання", "ДУ зміна плати"),
    "du_holiday": COSTS_DOCUMENTS["du_holiday"],
    "du_stop": LEASE_DOCUMENTS["du_stop"],
    "du_suspend": SUBLEASE_DOCUMENTS["du_suspend"],
}
# безоплатный сервитут: КА «Власник» даёт нам место, денег нет
SERVITUDE_DOCUMENTS = {
    "contract": ("Договір про встановлення сервітуту", "Договір сервітуту"),
    "act_start": ("Акт про встановлення сервітуту", "Акт встановлення"),
    "act_end": ("Акт про припинення сервітуту", "Акт припинення"),
    "du_stop": LEASE_DOCUMENTS["du_stop"],
}
# не про конкретный вид договора
OTHER_DOCUMENTS = {
    "du_rename": ("ДУ: зміна нашої назви", "ДУ зміна назви"),
    "memo_number": ("Службова записка: заміна поштомата", "СЗ заміна поштомата"),
}
# какие поля из fields.LEASE_INPUTS спрашивать для документа
LEASE_FIELDS = {
    "contract": ["property_number", "property_date", "premises_basis", "kp_tax_status", "kp_tax_payer", "kp_accountant_name", "kp_accountant_phone"],
    "act_accept": ["vat"],
    "act_start": ["vat"],
    "act_keys": ["vat"],
    "du_territory": ["vat", "price_change"],
    "act_network": ["vat"],
    "act_grace": ["grace_month_1", "grace_month_2", "grace_month_3", "vat"],
    "act_death": ["death_certificate"],
    "du_stop": ["last_day", "kp_bank"],
    "du_price": ["vat", "price_change", "kp_bank"],
    "du_holiday": ["act_ref", "holiday_from", "holiday_to", "vat", "kp_bank"],
    "du_suspend": ["suspend_from", "suspend_to", "resume_month", "resume_amount", "place_amount", "vat", "kp_bank"],
    "du_prolong": ["prolong_to", "prolong_clause", "prolong_count"],
}
LEASE_FIELDS["du_suspend_prior"] = LEASE_FIELDS["du_suspend"]
LEASE_FIELDS["du_minimum"] = ["min_month", "min_amount", "vat", "normal_from", "fee_basis", "premises_act",
                              "premises_act_date", "kp_bank"]
LEASE_FIELDS["memo_number"] = ["locker_old", "locker_place", "locker_new"]
FAMILIES = {
    "placement": ("Розміщення поштоматів (нам платять)", DOCUMENTS),
    "lease": ("Оренда місця під поштомат (платимо ми)", LEASE_DOCUMENTS),
    "sublease": ("Суборенда місця під поштомат (платимо ми)", SUBLEASE_DOCUMENTS),
    "costs": ("Участь у витратах на утримання будинку (платимо ми)", COSTS_DOCUMENTS),
    "service": ("Утримання місць розміщення (платимо ми)", SERVICE_DOCUMENTS),
    "servitude": ("Сервітут (безоплатний)", SERVITUDE_DOCUMENTS),
    "other": ("Інші документи", OTHER_DOCUMENTS),
}
# с какими типами КА бывает вид договора; у остальных с ФОП, физлицами и юрлицами
KINDS = {"costs": ("osbb",), "service": ("tov",), "servitude": ("osbb", "tov"),
         "other": ("fop", "fiz", "tov", "osbb")}
UNPLACED = ("placement", "service", "servitude")  # договор не делится на уличный и внутренний
PLACEMENTS = {"outdoor": "вуличний", "indoor": "внутрішній", "network": "мережа"}
SIGNERS = {"director": "директор", "edo": "директор (ЕДО)", "rep": "представник за довіреністю"}

# что подставить, если поле пустое: прочерк, чтобы дописать от руки
BLANKS = {
    "contract_number": "_______", "city": "________", "kp_name": "________________________",
    "kp_code": "______________", "kp_reg_date": "__________", "kp_reg_number": "____________________",
    "kp_address": "______________________", "kp_iban": "_____________________________",
    "kp_tax": "______________________", "kp_phone": "_________________", "kp_email": "_________________",
    "kp_short": "____________", "nb_rep": "______________", "nb_proxy_number": "___",
    "nb_proxy_date": "___", "doc_number": "___", "kp_edrpou": "______________",
    "kp_short_name": "ТОВ «____________________»", "kp_signer_genitive": "директора ____________________",
    "kp_signer_basis": "Статуту", "kp_passport": "серія ___ № _______",
    "kp_signer_position": "Директор", "kp_vat": "______________",
    # аренда, см. docs/lease_fop.md
    "premises_basis": "______________", "kp_tax_status": "має статус ______________",
    "kp_accountant_name": "______________", "kp_accountant_phone": "______________",
    "kp_bank": "______________", "vat": "______________", "price_change": "змінити",
    "death_certificate": "______________", "grace_month_1": "__________ 202_ р.",
    "grace_month_2": "__________ 202_ р.", "grace_month_3": "__________ 202_ р.",
    # субаренда, см. docs/sublease.md
    "resume_month": "__________ 202_ року", "prolong_clause": "___", "prolong_count": "__ (__________)",
    # содержание мест, см. docs/service.md
    "kp_tax_payer": "______________", "act_ref": "_____",
    # сервитут, см. docs/servitude.md
    "property_number": "___", "property_date": "__.__.______",
    # прочее, см. docs/misc.md
    "min_month": "__________ 202_ року", "locker_old": "______", "locker_place": "______", "locker_new": "______",
    "premises_act": "__",
}
# у ОСББ свои названия и должность подписанта
OSBB_BLANKS = {
    "kp_name": "Об’єднання співвласників багатоквартирного будинку «________________»",
    "kp_short_name": "ОСББ «________________»", "kp_signer_position": "Голова правління",
    "kp_signer_genitive": "голови правління ____________________",
}
BLANKS = {**{key: "______________" for key in SETTING_KEYS}, **BLANKS}


class FillError(ValueError):
    pass


def long_date(iso):
    """2026-12-30 -> «30» грудня 2026"""
    if not iso:
        return "«___» ____________ 20__"
    try:
        d = date.fromisoformat(iso)
    except ValueError:
        raise FillError(f"Неверная дата: {iso}")
    return f"«{d.day:02d}» {MONTHS[d.month - 1]} {d.year}"


def plain_date(iso):
    """Без кавычек: 01 грудня 2025"""
    return long_date(iso).replace("«", "").replace("»", "") if iso else "__ __________ 202_"


def number(text, what):
    cleaned = re.sub(r"[\s\u00a0]|грн\.?", "", str(text)).replace(",", ".")
    try:
        value = Decimal(cleaned)
    except InvalidOperation:
        raise FillError(f"{what}: «{text}» не похоже на число")
    if not value.is_finite() or not 0 <= value < 10**9:
        raise FillError(f"{what}: недопустимое значение «{text}»")
    return value


def table_rows(rows):
    """-> (строки для таблицы, общая сумма или None). Плата указывается за один поштомат."""
    out, total, priced = [], Decimal(0), False
    rows = [r for r in rows if any(str(v).strip() for v in r.values())]
    for n, row in enumerate(rows or [{}], 1):
        keys = ("config", "qty", "state", "place", "price", "area", "spot", "basis", "term",
                "key", "key_qty", "key_cost")
        item = {k: str(row.get(k, "")).strip() for k in keys}
        if item["price"]:
            qty = number(item["qty"] or 1, f"Строка {n}, количество")
            total += qty * number(item["price"], f"Строка {n}, плата")
            priced = True
        item["n"] = f"{n}."
        item["area_text"] = area_text(item["area"], n) if item["area"] else ""
        out.append(item)
    return out, total if priced else None


def area_text(area, n):
    """1 -> «1 (один)», как в шаблонах аренды; дробная площадь остаётся цифрами."""
    value = number(area, f"Строка {n}, площадь")
    if value != value.to_integral_value():
        return area.replace(".", ",")
    return f"{int(value)} ({integer_words(int(value))})"


def total_area(rows):
    areas = [number(r["area"], f"Строка {n}, площадь") for n, r in enumerate(rows, 1) if r["area"]]
    return f"{sum(areas):f}".replace(".", ",") if areas else "________"


def find_template(document, kind, signer="director", family="placement", placement=None):
    """-> путь к встроенному шаблону или None.

    Приложения «нам платять» общие для всех типов КА и подписантов, у остальных свои на каждого.
    """
    if family not in FAMILIES or document not in FAMILIES[family][1] or signer not in SIGNERS or kind not in TYPES:
        return None
    if kind not in KINDS.get(family, ("fop", "fiz", "tov")):
        return None
    if signer == "edo" and family not in ("costs", "service"):  # отдельный договор директора для ЕДО
        return None
    if family == "other":  # один шаблон на все типы КА, подписывает директор
        path = TEMPLATES / f"other_{document}.docx"
        return path if signer == "director" and path.exists() else None
    if family != "placement":
        placed = document == "contract" and family not in UNPLACED
        if placed and (placement not in PLACEMENTS or (placement, family) == ("network", "lease")):
            return None
        parts = (family, document, kind, placement if placed else None, signer)
        path = TEMPLATES / f"{'_'.join(filter(None, parts))}.docx"
        if path.exists():
            return path
        # образец только там, где настоящих шаблонов аренды нет совсем
        demo = TEMPLATES / "demo_lease.docx"
        if family == "lease" and document == "contract" and demo.exists() \
                and not any(TEMPLATES.glob("lease_*.docx")):
            return demo
        return None
    name = f"contract_{kind}_{signer}" if document == "contract" else document
    path = TEMPLATES / f"{name}.docx"
    if path.exists():
        return path
    if document == "contract" and kind == "fop":
        return LOCAL if LOCAL.exists() else DEMO
    return None


def party_2(context, kind):
    """Сторона-2 в приложениях: преамбула и реквизиты по типу КА. Формулировки как в договорах."""
    c = context
    contacts = [f"IBAN: {c['kp_iban']}", f"тел. {c['kp_phone']}", f"email: {c['kp_email']}"]
    if kind in COMPANIES:
        name = c["kp_name"]
        rest = f", в особі {c['kp_signer_genitive']}, що діє на підставі {c['kp_signer_basis']}"
        title = [c["kp_short_name"]]
        details = [c["kp_address"], f"ЄДРПОУ: {c['kp_edrpou']}", contacts[0], c["kp_tax_line"], *contacts[1:]]
        if kind == "osbb" and c["kp_tax_line"] == BLANKS["kp_tax"]:
            details.remove(c["kp_tax_line"])  # ОСББ обычно не плательщик ПДВ
    elif kind == "fiz":
        name = f"Фізична особа — громадянин України {c['kp_name']}"
        rest = (f", що діє на підставі власного волевиявлення, паспорт {c['kp_passport']}, виданий "
                f"{c['kp_passport_by']}, реєстраційний номер облікової картки платника податків {c['kp_code']}")
        title = ["Фізична особа – громадянин України", c["kp_name"]]
        details = [f"РНОКПП {c['kp_code']}", c["kp_address"], *contacts]
    else:
        name = f"Фізична особа – підприємець {c['kp_name']}"
        rest = (f", РНОКПП {c['kp_code']}, що діє на підставі державної реєстрації в якості фізичної особи – "
                f"підприємця (дата реєстрації {c['kp_reg_date']}, номер реєстрації {c['kp_reg_number']})")
        title = ["Фізична особа – підприємець", c["kp_name"]]
        details = [f"РНОКПП {c['kp_code']}", c["kp_address"], contacts[0], c["kp_tax_line"], *contacts[1:]]
    return {"party_2_name": name, "party_2_rest": rest, "party_2_title": title, "party_2_details": details}


def other_inputs(values, context, kind):
    """Поля доплаты за минимальный период и записки о замене почтомата."""
    text = lambda key: str(values.get(key, "")).strip()
    amount = number(text("min_amount"), "Плата за месяц") if text("min_amount") else None
    vat_sum = f"{amount / 6:,.2f}".replace(",", " ").replace(".", ",") if amount is not None else "_________"
    vat_part = {"з ПДВ": f"у тому числі ПДВ 20% — {vat_sum} грн", "без ПДВ": "без ПДВ"}.get(
        text("vat"), "[у тому числі ПДВ 20% — _________ грн / без ПДВ]")
    act_date = date_digits(text("premises_act_date")) if text("premises_act_date") else "______"
    basis = {
        "Договором": "Договором.",
        "Актом приймання-передачі":
            f"Актом приймання-передачі нежитлового приміщення №{context['premises_act']} від {act_date}.",
    }.get(text("fee_basis"), "Договором/Актом приймання-передачі нежитлового приміщення №__ від ______.")
    short = context["kp_short"] if context["kp_short"] != BLANKS["kp_short"] else "______________"
    title = {"fop": f"ФОП {short}", "fiz": short}.get(kind, context["kp_short_name"])
    return {"min_amount": amount_full(amount) if amount is not None
            else "___________ грн (__________ гривень 00 копійок)",
            "vat_part": vat_part, "normal_from": plain_date(text("normal_from")), "fee_basis_phrase": basis,
            "kp_title": title}


def fill(values, template=None):
    """values: поля формы. -> байты готового .docx"""
    context = {key: str(values.get(key, "")).strip() for key in BLANKS}
    kind = values.get("type") or "fop"
    document = values.get("document") or "contract"
    signatory = str(values.get("kp_signer_name", "")).strip() if kind in COMPANIES else context["kp_name"]
    context["kp_short"] = short_name(signatory) if signatory else ""
    vat = str(values.get("kp_vat", "")).strip()
    tax = ", ".join(filter(None, [f"ІПН № {vat}" if vat else "", context["kp_tax"]]))
    passport_by = " ".join(str(values.get(k, "")).strip() for k in ("kp_passport_issuer", "kp_passport_date"))
    blanks = {**BLANKS, **(OSBB_BLANKS if kind == "osbb" else {})}
    context = {key: value or blanks.get(key, "____________") for key, value in context.items()}
    if kind == "tov" and not str(values.get("kp_name", "")).strip():
        context["kp_name"] = "Товариство з обмеженою відповідальністю «________________»"
    context["kp_tax_line"] = tax or BLANKS["kp_tax"]
    context["kp_passport_by"] = passport_by.strip() or "______________________________"
    city = str(values.get("city", "")).strip()
    context["city_kyiv"] = city or "Київ"
    # в шаблонах аренды перед городом своё «м.» не стоит: село вводят как «с. …»
    named = re.match(r"(м|с|смт|с-ще|місто|село|селище)[.\s]", city, re.I)
    context["city_full"] = city if named else f"м. {context['city']}"
    context["city_top"] = context["city_full"] if city else "м. Київ"
    if context["nb_proxy_date"] != BLANKS["nb_proxy_date"]:
        context["nb_proxy_date"] = date_digits(context["nb_proxy_date"])
    if context["property_date"] != BLANKS["property_date"]:
        context["property_date"] = date_digits(context["property_date"])
    context["contract_date"] = long_date(values.get("contract_date"))
    # у приложения своя дата: дату договора вместо неё подставлять нельзя
    context["act_date"] = long_date(values.get("act_date")
                                    or (values.get("contract_date") if document == "contract" else None))
    for key in ("end_date", "holiday_from", "holiday_to", "prolong_to", "last_day"):
        context[key] = long_date(values.get(key))
    for key in ("suspend_from", "suspend_to"):
        context[key] = plain_date(values.get(key))
    for key, what in (("resume_amount", "Плата після паузи"), ("place_amount", "Плата за одне місце")):
        amount = str(values.get(key, "")).strip()
        context[key] = amount_full(number(amount, what)) if amount else "_____ грн (______________________________)"
    # «починаючи з липня»: месяц после первого оплачиваемого
    first = (context["resume_month"].split() or [""])[0].lower()
    context["month_after"] = MONTHS[(MONTH_NAMES.index(first) + 1) % 12] if first in MONTH_NAMES else "__________"
    context["vat_paid"] = {"з ПДВ": "зі сплатою ПДВ", "без ПДВ": "без сплати ПДВ"}.get(
        context["vat"], "зі сплатою або без сплати ПДВ")
    context["vat_included"] = {"з ПДВ": "у тому числі ПДВ", "без ПДВ": "без ПДВ"}.get(context["vat"], context["vat"])
    context["vat_phrase"] = {"з ПДВ": "з урахуванням та сплатою ПДВ", "без ПДВ": "без урахування та сплати ПДВ"}.get(
        context["vat"], "з урахуванням та сплатою або без урахування та сплати ПДВ")
    context["territory_action"] = {"збільшити": "включити у таблицю", "зменшити": "виключити з таблиці"}.get(
        context["price_change"], "включити/виключити у таблицю/з таблиці")
    manager = str(values.get("manager_name", "")).strip()
    context["manager_short"] = short_name(manager) if manager else "____________"
    base = str(values.get("contract_date") or "")
    context["contract_date_digits"] = date_digits(base) if base else "__.__.20__"
    context["paper"] = values.get("signing") == "paper"
    context["rows"], total = table_rows(values.get("rows") or [])
    places = sum(1 for row in values.get("rows") or [] if any(str(v).strip() for v in row.values()))
    context["places"] = places_genitive(places) if 0 < places < 1000 else "___ (______) Місць"
    context["total"] = amount_full(total) if total is not None else "_____ (___________________________________)"
    context["rent"] = (amount_rent(total) if total is not None
                       else "_____ (___________________________________) гривень __ коп.")

    context["total_area"] = total_area(context["rows"])
    hryvni, kopiiky = split_amount(total) if total is not None else ("______", "__")
    context["total_short"] = f"{hryvni} грн. {kopiiky:0>2} коп."

    context.update(other_inputs(values, context, kind))
    context.update(party_2(context, kind))

    template = template or find_template(document, kind, values.get("signer") or "director",
                                         values.get("family") or "placement", values.get("placement"))
    if template is None:
        raise FillError("Нет шаблона для этого документа, см. README, раздел «Шаблоны»")
    template = DocxTemplate(template)
    template.render(context, autoescape=True)
    out = io.BytesIO()
    template.save(out)
    return out.getvalue()


def date_digits(iso):
    try:
        return date.fromisoformat(iso).strftime("%d.%m.%Y")
    except ValueError:
        return iso
