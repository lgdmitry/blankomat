"""Сумма прописом по-украински."""
from decimal import ROUND_HALF_UP, Decimal

ONES = ["", "один", "два", "три", "чотири", "п'ять", "шість", "сім", "вісім", "дев'ять",
        "десять", "одинадцять", "дванадцять", "тринадцять", "чотирнадцять", "п'ятнадцять",
        "шістнадцять", "сімнадцять", "вісімнадцять", "дев'ятнадцять"]
TENS = ["", "", "двадцять", "тридцять", "сорок", "п'ятдесят", "шістдесят", "сімдесят",
        "вісімдесят", "дев'яносто"]
HUNDREDS = ["", "сто", "двісті", "триста", "чотириста", "п'ятсот", "шістсот", "сімсот",
            "вісімсот", "дев'ятсот"]
UNITS = [  # (формы: 1, 2-4, 5+), женский род
    (("гривня", "гривні", "гривень"), True),
    (("тисяча", "тисячі", "тисяч"), True),
    (("мільйон", "мільйони", "мільйонів"), False),
    (("мільярд", "мільярди", "мільярдів"), False),
]


def plural(n, forms):
    if 11 <= n % 100 <= 14:
        return forms[2]
    return forms[0] if n % 10 == 1 else forms[1] if 2 <= n % 10 <= 4 else forms[2]


def triple(n, female):
    words = [HUNDREDS[n // 100]]
    rest = n % 100
    if rest >= 20:
        words.append(TENS[rest // 10])
        rest %= 10
    if female and rest in (1, 2):
        words.append("одна" if rest == 1 else "дві")
    else:
        words.append(ONES[rest])
    return [w for w in words if w]


def amount_words(amount):
    amount = Decimal(amount).quantize(Decimal("0.01"), ROUND_HALF_UP)
    if not 0 <= amount < 10**12:
        raise ValueError("сумма вне допустимого диапазона")
    hryvni, kopiiky = divmod(int(amount * 100), 100)
    words = []
    for power in range(3, -1, -1):
        group = hryvni // 1000**power % 1000
        forms, female = UNITS[power]
        if group:
            words += triple(group, female)
        if power and group:
            words.append(plural(group, forms))
    words = words or ["нуль"]
    words.append(plural(hryvni, UNITS[0][0]))
    kop = plural(kopiiky, ("копійка", "копійки", "копійок"))
    return f"{' '.join(words)} {kopiiky:02d} {kop}"


def amount_full(amount):
    amount = Decimal(amount).quantize(Decimal("0.01"), ROUND_HALF_UP)
    digits = f"{amount:,.2f}".replace(",", " ").replace(".", ",")
    return f"{digits} грн ({amount_words(amount)})"
