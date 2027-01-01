"""Шаблоны аренды места под почтомат: какой исходный файл чем является.

Ключ: имя файла без расширения и без даты редакции в конце.
Значение: документ, тип КА, размещение (None, если документ общий), подписант.
"""
import re
import unicodedata

FILES = {
    "Дог оренди ФОП вуличний поштомат - директор (ЕДО)": ("contract", "fop", "outdoor", "director"),
    "Дог оренди ФОП вуличний поштомат - представник": ("contract", "fop", "outdoor", "rep"),
    "Дог оренди ФОП внутрішній поштомат - директор ЕДО": ("contract", "fop", "indoor", "director"),
    "Дог оренди ФОП внутрішній поштомат - представник": ("contract", "fop", "indoor", "rep"),
    "АПП 1 оренда ФОП - директор — (в т.ч. ЕДО)": ("act_accept", "fop", None, "director"),
    "АПП 1 оренда ФОП - представник": ("act_accept", "fop", None, "rep"),
    "АПП 2 оренда ФОП - директор - (в т.ч. ЕДО)": ("act_return", "fop", None, "director"),
    "АПП 2 оренда ФОП - представник": ("act_return", "fop", None, "rep"),
    # акт приёма с 1 грн за первые два месяца
    "Оренда indoor outdoor ФОП 1 грн АПП 1 - директор — (в т.ч. з можливістю підписання в ЕДО)":
        ("act_grace", "fop", None, "director"),
    "Оренда ФОП indoor outdoor 1 грн АПП 1 - представник": ("act_grace", "fop", None, "rep"),
    "АПП 2 у зв_язку зі смертю КА оренда ФОП- представник": ("act_death", "fop", None, "rep"),
    "ДУ припинення дії Дог оренди ФОП - директор (в т.ч. ЕДО)": ("du_stop", "fop", None, "director"),
    "ДУ припинення дії Дог оренди ФОП - представник": ("du_stop", "fop", None, "rep"),
    "ДУ про зміну орендної плати ФОП - директор — (в т.ч. ЕДО)": ("du_price", "fop", None, "director"),
    "ДУ про зміну орендної плати ФОП - представник": ("du_price", "fop", None, "rep"),
    "ДУ про орендні канікули ФОП - директор — (в т.ч. ЕДО)": ("du_holiday", "fop", None, "director"),
    "ДУ про орендні канікули ФОП - представник": ("du_holiday", "fop", None, "rep"),
}


def key(name):
    """Различия в пробелах, регистре и дате редакции не мешают узнать файл."""
    name = unicodedata.normalize("NFC", name).casefold().removesuffix(".docx")
    name = re.sub(r"\s*\d\d\.\d\d\.(\d{4}|\d\d)\s*$", "", name)
    return " ".join(name.split())


KNOWN = {key(name): value for name, value in FILES.items()}


def template_name(filename):
    """-> имя шаблона программы или None, если файл не из этого набора."""
    found = KNOWN.get(key(filename))
    return "_".join(filter(None, ("lease", *found))) if found else None
