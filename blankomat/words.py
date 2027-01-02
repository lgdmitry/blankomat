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


def integer_words(n, female=False):
    """Целое число прописью. female: род того, что считаем (гривня женского, метр мужского)."""
    words = []
    for power in range(3, -1, -1):
        group = n // 1000**power % 1000
        forms, unit_female = UNITS[power]
        if group:
            words += triple(group, unit_female if power else female)
        if power and group:
            words.append(plural(group, forms))
    return " ".join(words or ["нуль"])


def split_amount(amount):
    """-> (гривны, копейки)"""
    amount = Decimal(amount).quantize(Decimal("0.01"), ROUND_HALF_UP)
    if not 0 <= amount < 10**12:
        raise ValueError("сумма вне допустимого диапазона")
    return divmod(int(amount * 100), 100)


def amount_words(amount):
    hryvni, kopiiky = split_amount(amount)
    noun = plural(hryvni, UNITS[0][0])
    kop = plural(kopiiky, ("копійка", "копійки", "копійок"))
    return f"{integer_words(hryvni, female=True)} {noun} {kopiiky:02d} {kop}"


def amount_full(amount):
    amount = Decimal(amount).quantize(Decimal("0.01"), ROUND_HALF_UP)
    digits = f"{amount:,.2f}".replace(",", " ").replace(".", ",")
    return f"{digits} грн ({amount_words(amount)})"


def amount_rent(amount):
    """Как в шаблонах аренды: 300 (триста) гривень 00 коп."""
    hryvni, kopiiky = split_amount(amount)
    digits = f"{hryvni:,}".replace(",", " ")
    noun = plural(hryvni, UNITS[0][0])
    return f"{digits} ({integer_words(hryvni, female=True)}) {noun} {kopiiky:02d} коп."


GENITIVE_ONES = ["", "одного", "двох", "трьох", "чотирьох", "п'яти", "шести", "семи", "восьми", "дев'яти",
                 "десяти", "одинадцяти", "дванадцяти", "тринадцяти", "чотирнадцяти", "п'ятнадцяти",
                 "шістнадцяти", "сімнадцяти", "вісімнадцяти", "дев'ятнадцяти"]
GENITIVE_TENS = ["", "", "двадцяти", "тридцяти", "сорока", "п'ятдесяти", "шістдесяти", "сімдесяти",
                 "вісімдесяти", "дев'яноста"]
GENITIVE_HUNDREDS = ["", "ста", "двохсот", "трьохсот", "чотирьохсот", "п'ятисот", "шестисот", "семисот",
                     "восьмисот", "дев'ятисот"]


def places_genitive(n):
    """«з утримання 2 (двох) Місць»; n от 1 до 999."""
    rest = n % 100
    words = [GENITIVE_HUNDREDS[n // 100]]
    words += [GENITIVE_TENS[rest // 10], GENITIVE_ONES[rest % 10]] if rest >= 20 else [GENITIVE_ONES[rest]]
    noun = "Місця" if n % 10 == 1 and rest != 11 else "Місць"
    return f"{n} ({' '.join(filter(None, words))}) {noun}"
