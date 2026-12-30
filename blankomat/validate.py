"""Контрольные цифры: ловят большинство ошибок распознавания и опечаток."""


def iban_ok(iban):
    iban = iban.replace(" ", "").upper()
    if len(iban) != 29 or not iban.startswith("UA") or not iban[2:].isdigit():
        return False
    return int("".join(str(int(c, 36)) for c in iban[4:] + iban[:4])) % 97 == 1


def rnokpp_ok(code):
    if len(code) != 10 or not code.isdigit():
        return False
    weights = (-1, 5, 7, 9, 4, 6, 10, 5, 7)
    return sum(int(d) * w for d, w in zip(code, weights)) % 11 % 10 == int(code[9])
