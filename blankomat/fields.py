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
        "label": "Юрособа (ТОВ, УК, ПП, АТ)",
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
    "osbb": {
        "label": "ОСББ / ЖБК",
        "fields": {
            "kp_name": "Повна назва (Об’єднання співвласників … «…»)",
            "kp_short_name": "Скорочена назва (ОСББ «…»)",
            "kp_edrpou": "ЄДРПОУ",
            "kp_address": "Юридична адреса",
            "kp_iban": "IBAN",
            "kp_vat": "ІПН (якщо є)",
            "kp_signer_position": "Посада підписанта",
            "kp_signer_name": "ПІБ підписанта",
            "kp_signer_genitive": "В особі (посада і ПІБ, родовий відмінок)",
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
        "auto": ["kp_name", "kp_code", "kp_passport", "kp_passport_date", "kp_address", "kp_iban", "kp_phone",
                 "kp_email"],
    },
}
TYPES["fop"]["auto"] = list(TYPES["fop"]["fields"])
COMPANIES = ("tov", "osbb")  # за них подписывает названный в форме человек

# поля самого договора, общие для всех типов
CONTRACT = {"city": "Населений пункт", "contract_number": "Номер договору", "contract_date": "Дата договору"}


# поля документов аренды и субаренды, которых нет в карточке КА: вводятся вручную
LEASE_INPUTS = {
    "premises_basis": {"label": "Право КА на приміщення («на підставі …»)"},
    "kp_tax_status": {"label": "Фраза про податки КА в договорі («має статус …»)"},
    "kp_tax_payer": {"label": "Податки КА в договорі («є платником …»)"},
    "kp_accountant_name": {"label": "Відповідальний за бухоблік КА (ПІП)"},
    "kp_accountant_phone": {"label": "Його телефон"},
    "kp_bank": {"label": "Банк КА (повністю: «АТ КБ «ПРИВАТБАНК»)"},
    "vat": {"label": "Сума (ПДВ)", "options": ["", "з ПДВ", "без ПДВ"]},
    "price_change": {"label": "Плату (кількість територій)", "options": ["", "збільшити", "зменшити"]},
    "last_day": {"label": "Останній день дії договору", "type": "date"},
    "holiday_from": {"label": "Канікули з", "type": "date"},
    "holiday_to": {"label": "Канікули по", "type": "date"},
    "prolong_to": {"label": "Продовжити договір до", "type": "date"},
    "prolong_clause": {"label": "Номер пункту договору про строк дії"},
    "prolong_count": {"label": "Кількість автопролонгацій («3 (трьома)»)"},
    "suspend_from": {"label": "Плата не нараховується з", "type": "date"},
    "suspend_to": {"label": "Плата не нараховується по", "type": "date"},
    "resume_month": {"label": "Перший місяць з платою («червень 2026 року»)"},
    "resume_amount": {"label": "Плата з цього місяця, грн"},
    "place_amount": {"label": "Далі за одне місце на місяць, грн"},
    "act_ref": {"label": "Номер Акту-опису, що змінюється"},
    "property_number": {"label": "Витяг з реєстру речових прав, №"},
    "property_date": {"label": "Дата витягу", "type": "date"},
    "min_month": {"label": "Місяць з окремою платою («грудень 2026 року»)"},
    "min_amount": {"label": "Плата за цей місяць, грн"},
    "normal_from": {"label": "Звичайна плата з", "type": "date"},
    "fee_basis": {"label": "Звичайна плата за", "options": ["", "Договором", "Актом приймання-передачі"]},
    "premises_act": {"label": "Номер акта приймання-передачі"},
    "premises_act_date": {"label": "Дата цього акта", "type": "date"},
    "locker_old": {"label": "Номер старого поштомата"},
    "locker_place": {"label": "Де стоїть («ЖК …», адреса)"},
    "locker_new": {"label": "Номер нового поштомата"},
    "death_certificate": {"label": "Свідоцтво про смерть (серія і номер)"},
    "grace_month_1": {"label": "Перший пільговий місяць («вересень 2026 р.»)"},
    "grace_month_2": {"label": "Другий пільговий місяць"},
    "grace_month_3": {"label": "Повна плата починаючи з"},
}


def template_fields(kind):
    """Что можно подставить в пропуск своего шаблона."""
    fields = dict(TYPES[kind]["fields"])
    if kind not in COMPANIES:
        fields["kp_short"] = "Прізвище та ініціали"
    return {**fields, **CONTRACT}
