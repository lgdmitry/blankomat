"""Наши реквизиты и данные менеджера. Хранятся только на этом компьютере, не в git."""
import json
from pathlib import Path

PATH = Path(__file__).resolve().parent.parent / "settings.json"
KEYS = [
    "company_director", "company_director_dative", "company_director_signature", "company_address", "company_code", "company_iban", "company_vat",
    "company_email", "company_phone", "manager_name", "manager_phone",
    "nb_rep", "nb_proxy_number", "nb_proxy_date",
]


def load():
    try:
        data = json.loads(PATH.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        data = {}
    return {key: str(data.get(key, "")) for key in KEYS}


def save(values):
    data = {key: str(values.get(key, "")).strip() for key in KEYS}
    temp = PATH.with_suffix(".tmp")
    temp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(PATH)
