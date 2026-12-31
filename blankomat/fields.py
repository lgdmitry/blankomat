"""Типы контрагентов и их поля.

fields: что показывать в форме. auto: что ищется в документах; остальное вводится
вручную, пока для типа нет проверенных на примерах правил.
"""
TYPES = {
    "fop": {
        "label": "ФОП",
        "fields": {
            "kp_name": "ПІБ ФОП",
            "kp_code": "РНОКПП",
            "kp_address": "Адреса",
            "kp_iban": "IBAN",
            "kp_tax": "Податковий статус",
            "kp_phone": "Телефон",
            "kp_email": "Email",
            "kp_reg_date": "Дата держреєстрації",
            "kp_reg_number": "Номер запису про держреєстрацію",
        },
    },
    "tov": {
        "label": "ТОВ",
        "fields": {
            "kp_name": "Повна назва (Товариство з … «…»)",
            "kp_short_name": "Скорочена назва (ТОВ «…»)",
            "kp_edrpou": "ЄДРПОУ",
            "kp_address": "Юридична адреса",
            "kp_iban": "IBAN",
            "kp_vat": "ІПН платника ПДВ",
            "kp_tax": "Податковий статус",
            "kp_signer_position": "Посада підписанта",
            "kp_signer_name": "ПІБ підписанта",
            "kp_signer_genitive": "В особі (посада і ПІБ, родовий відмінок)",
            "kp_signer_basis": "Діє на підставі",
            "kp_reg_date": "Дата держреєстрації",
            "kp_reg_number": "Номер запису про держреєстрацію",
            "kp_phone": "Телефон",
            "kp_email": "Email",
        },
        "auto": ["kp_iban", "kp_phone", "kp_email"],
    },
    "fiz": {
        "label": "Фізособа",
        "fields": {
            "kp_name": "ПІБ",
            "kp_code": "РНОКПП",
            "kp_passport": "Паспорт («серія КМ № …» або «№ …» ID-картки)",
            "kp_passport_issuer": "Ким виданий",
            "kp_passport_date": "Коли виданий",
            "kp_birth_date": "Дата народження",
            "kp_address": "Адреса реєстрації",
            "kp_iban": "IBAN",
            "kp_phone": "Телефон",
            "kp_email": "Email",
        },
        "auto": ["kp_code", "kp_iban", "kp_phone", "kp_email"],
    },
}
TYPES["fop"]["auto"] = list(TYPES["fop"]["fields"])

# поля самого договора, общие для всех типов
CONTRACT = {"city": "Населений пункт", "contract_number": "Номер договору", "contract_date": "Дата договору"}


def template_fields(kind):
    """Что можно подставить в пропуск своего шаблона."""
    fields = dict(TYPES[kind]["fields"])
    if kind != "tov":
        fields["kp_short"] = "Прізвище та ініціали"
    return {**fields, **CONTRACT}
