"""Заполнение шаблона договора."""
import io
import re
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

from docxtpl import DocxTemplate

from .parse import short_name
from .settings import KEYS as SETTING_KEYS
from .words import amount_full

TEMPLATES = Path(__file__).resolve().parent.parent / "templates_docx"
DEMO = TEMPLATES / "demo.docx"
LOCAL = TEMPLATES / "fop_poshtomat.docx"  # настоящий договор, в репозиторий не входит
MONTHS = ["січня", "лютого", "березня", "квітня", "травня", "червня", "липня",
          "серпня", "вересня", "жовтня", "листопада", "грудня"]

# что подставить, если поле пустое: прочерк, чтобы дописать от руки
BLANKS = {
    "contract_number": "_______", "city": "________", "kp_name": "________________________",
    "kp_code": "______________", "kp_reg_date": "__________", "kp_reg_number": "____________________",
    "kp_address": "______________________", "kp_iban": "_____________________________",
    "kp_tax": "______________________", "kp_phone": "_________________", "kp_email": "_________________",
    "kp_short": "____________", "nb_rep": "______________", "nb_proxy_number": "___",
    "nb_proxy_date": "___",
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
        item = {k: str(row.get(k, "")).strip() for k in ("config", "qty", "state", "place", "price")}
        if item["price"]:
            qty = number(item["qty"] or 1, f"Строка {n}, количество")
            total += qty * number(item["price"], f"Строка {n}, плата")
            priced = True
        item["n"] = f"{n}."
        out.append(item)
    return out, total if priced else None


def fill(values, template=None):
    """values: поля формы. -> байты готового .docx"""
    context = {key: str(values.get(key, "")).strip() for key in BLANKS}
    context["kp_short"] = short_name(context["kp_name"]) if context["kp_name"] else ""
    context = {key: value or BLANKS[key] for key, value in context.items()}
    if context["nb_proxy_date"] != BLANKS["nb_proxy_date"]:
        context["nb_proxy_date"] = date_digits(context["nb_proxy_date"])
    context["contract_date"] = long_date(values.get("contract_date"))
    context["act_date"] = long_date(values.get("act_date") or values.get("contract_date"))
    context["rows"], total = table_rows(values.get("rows") or [])
    context["total"] = amount_full(total) if total is not None else "_____ (___________________________________)"

    template = DocxTemplate(template or (LOCAL if LOCAL.exists() else DEMO))
    template.render(context, autoescape=True)
    out = io.BytesIO()
    template.save(out)
    return out.getvalue()


def date_digits(iso):
    try:
        return date.fromisoformat(iso).strftime("%d.%m.%Y")
    except ValueError:
        return iso
