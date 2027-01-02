"""Файл (PDF, DOCX, фото, скриншот) -> текст."""
import io
import os
import re
import shutil
import subprocess
import zipfile
from pathlib import Path
from xml.etree import ElementTree

import pypdfium2
from PIL import Image, ImageChops, ImageFilter, ImageOps

ROOT = Path(__file__).resolve().parent.parent
IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
OCR_WIDTH = 2800  # мелкие скриншоты увеличиваем до этой ширины, иначе теряются цифры


class ExtractError(Exception):
    pass


def find_tesseract():
    candidates = [os.environ.get("TESSERACT_CMD"), shutil.which("tesseract")]
    for var, sub in (("ProgramFiles", "Tesseract-OCR"),
                     ("ProgramFiles(x86)", "Tesseract-OCR"),
                     ("LOCALAPPDATA", r"Programs\Tesseract-OCR")):
        if os.environ.get(var):
            candidates.append(os.path.join(os.environ[var], sub, "tesseract.exe"))
    return next((c for c in candidates if c and os.path.isfile(c)), None)


def run_tesseract(image, *args):
    png = io.BytesIO()
    image.save(png, "PNG")
    # Картинку передаём через stdin, а tessdata по относительному пути:
    # так не мешают русские буквы в путях Windows.
    return subprocess.run(
        [find_tesseract(), "stdin", "stdout", "--tessdata-dir", "tessdata", *args],
        input=png.getvalue(), capture_output=True, cwd=ROOT, timeout=120,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )


def upright(image):
    """Поворачивает снятое боком или вверх ногами."""
    result = run_tesseract(image, "--psm", "0")
    m = re.search(rb"Rotate: (\d+)", result.stdout)
    sure = re.search(rb"Orientation confidence: ([\d.]+)", result.stdout)
    # на коротких скриншотах угол бывает угадан наугад, тогда не трогаем
    ok = result.returncode == 0 and m and sure and float(sure.group(1)) >= 1.5
    angle = int(m.group(1)) if ok else 0
    return image.rotate(-angle, expand=True) if angle else image


def flatten(image):
    """Убирает тени и неровный свет: вычитает фон."""
    small = image.resize((max(1, image.width // 8), max(1, image.height // 8)), Image.BOX)
    background = small.filter(ImageFilter.MaxFilter(5)).filter(ImageFilter.GaussianBlur(4))
    return ImageChops.subtract(image, background.resize(image.size, Image.BILINEAR), 1, 255)


def deskew(image):
    """Выравнивает небольшой наклон: у ровных строк самый контрастный профиль по высоте."""
    ink = image.resize((600, max(1, round(image.height * 600 / image.width))))
    ink = ink.point(lambda v: 255 if v < 170 else 0).convert("F")

    def sharpness(angle):
        turned = ink.rotate(angle, Image.BILINEAR)
        rows = list(turned.resize((1, turned.height), Image.BOX).getdata())
        return sum((a - b) ** 2 for a, b in zip(rows, rows[1:]))

    best = max((a / 4 for a in range(-40, 41)), key=sharpness)
    if abs(best) < 0.5:
        return image
    return image.rotate(best, Image.BICUBIC, expand=True, fillcolor=255)


def ocr(image):
    tesseract = find_tesseract()
    if not tesseract:
        raise ExtractError("Не найден Tesseract, без него фото и скриншоты не читаются (см. README)")
    image = ImageOps.exif_transpose(image).convert("L")
    image = flatten(upright(image))
    if image.width < OCR_WIDTH:
        k = min(3, OCR_WIDTH / image.width)  # сильнее увеличивать вредно: рвутся номера
        image = image.resize((round(image.width * k), round(image.height * k)), Image.LANCZOS)
    image = deskew(image)  # после увеличения: поворот меньше портит мелкие буквы
    return with_latin(read(image, "ukr"), read(image, "eng"))


def read(image, language):
    result = run_tesseract(image, "-l", language)
    if result.returncode != 0:
        raise ExtractError("Tesseract: " + result.stderr.decode("utf-8", "replace").strip()[:300])
    return result.stdout.decode("utf-8", "replace")


def with_latin(ukr, eng):
    """Украинская модель читает латиницу кириллицей, поэтому email и счёт берём из английской."""
    lines = eng.split("\n")
    emails = [l for l in lines if re.search(r"[\w.+-]+@[\w-]+\.\w+", l, re.A)]
    accounts = [l for l in lines if re.search(r"UA ?(?:\d ?){27}", l)]
    if emails:
        ukr = "\n".join(l for l in ukr.split("\n") if "@" not in l)
    return "\n".join([ukr, *emails, *accounts])


def docx_text(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        root = ElementTree.fromstring(z.read("word/document.xml"))
    lines = []
    for p in root.iter(W + "p"):
        parts = []
        for el in p.iter():
            if el.tag == W + "t":
                parts.append(el.text or "")
            elif el.tag in (W + "br", W + "cr"):
                parts.append("\n")
            elif el.tag == W + "tab" and W + "val" not in el.attrib:  # с val это настройка табуляции
                parts.append(" ")
        lines.append("".join(parts))
    return "\n".join(lines)


def is_blank(image):
    """Чистый белый лист: читать на нём нечего."""
    return image.convert("L").getextrema()[0] >= 250


def pdf_text(data):
    """-> (текст, способ: 'text' | 'ocr' | 'empty')."""
    pdf = pypdfium2.PdfDocument(data)
    pages, used_ocr = [], False
    try:
        for page in pdf:
            text = page.get_textpage().get_text_bounded()
            if len(text.strip()) < 50:  # скан без текстового слоя
                image = page.render(scale=300 / 72).to_pil()
                if is_blank(image):
                    if not text.strip():
                        continue
                else:
                    text = ocr(image)
                    used_ocr = True
            pages.append(text)
    finally:
        pdf.close()
    method = "ocr" if used_ocr else "text" if pages else "empty"
    return "\n".join(pages).replace("\r", ""), method


def extract(filename, data):
    """-> (текст, способ: 'text' | 'ocr' | 'empty'). Пустые файлы не ошибка, их пропускают."""
    suffix = Path(filename).suffix.lower()
    if not data:
        return "", "empty"
    try:
        if suffix == ".pdf":
            return pdf_text(data)
        if suffix == ".docx":
            return docx_text(data), "text"
        if suffix in IMAGE_SUFFIXES:
            image = Image.open(io.BytesIO(data))
            return ("", "empty") if is_blank(image) else (ocr(image), "ocr")
    except ExtractError:
        raise
    except Exception as e:
        raise ExtractError(f"Не удалось прочитать файл ({type(e).__name__})") from e
    raise ExtractError(f"Формат {suffix or 'без расширения'} не поддерживается (нужен PDF, DOCX, JPG, PNG)")
