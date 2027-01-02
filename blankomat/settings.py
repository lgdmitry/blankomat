"""Наши реквизиты и данные менеджеров. Хранятся только на этом компьютере, не в git."""
import json
from pathlib import Path

PATH = Path(__file__).resolve().parent.parent / "settings.json"
COMPANY_KEYS = [
    "company_director", "company_director_dative", "company_director_signature", "company_address", "company_code", "company_iban", "company_vat",
    "company_email", "company_phone",
]
# у каждого менеджера свои: он ответственный по договору и он же представитель по доверенности
MANAGER_KEYS = ["manager_name", "manager_phone", "nb_rep", "nb_proxy_number", "nb_proxy_date"]
KEYS = COMPANY_KEYS + MANAGER_KEYS


def clean(data):
    result = {key: str(data.get(key, "")).strip() for key in COMPANY_KEYS}
    # в старом файле менеджер один, и его поля лежат рядом с реквизитами
    managers = [{key: str(m.get(key, "")).strip() for key in MANAGER_KEYS}
                for m in data.get("managers", [data])]
    result["managers"] = [m for m in managers if any(m.values())]
    return result


def load():
    try:
        data = json.loads(PATH.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        data = {}
    return clean(data)


def save(values):
    temp = PATH.with_suffix(".tmp")
    temp.write_text(json.dumps(clean(values), ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(PATH)
