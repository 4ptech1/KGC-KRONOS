"""A worker's document to text (D149, D150): PDF, photo, Word or plain text, with identity numbers masked.

A PDF page that carries its own text is read from it. A scanned page, or a photo, goes to Tesseract on this PC: it is
first turned upright (Tesseract's orientation check), a small photo is enlarged, the language follows the script the
check finds, and a poor reading is tried again with adaptive thresholding. Nothing leaves the computer.

`read_file` masks Aadhaar, PAN, passport and account numbers to their last four characters before it returns, so no
caller can write a full one. Before masking it notes the facts the numbers prove (`facts`): an Aadhaar number that
passes its Verhoeff check, a passport's machine-readable lines with their check digits, a PAN's format; only last
fours, dates, sex and names are kept from them. Each page also says what it is (`kind`: cv, aadhaar, pan, passport,
certificate, bank, other) and, for a scan, where each line sits (`boxes`, one per text line).

pypdfium2 (requirements-reader.txt) is needed for PDFs and JPEG photos, Tesseract 5 for scans and photos; Word and
text files need neither.
"""
import datetime as dt
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from xml.etree import ElementTree

IMAGES = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".webp"}
SUPPORTED = IMAGES | {".pdf", ".docx", ".txt"}
DPI = 300
MAX_SIDE = 3600        # pixels: a photo saved as a huge PDF page is not rendered larger than this
SMALL_SIDE = 2400      # pixels: a photo smaller than this is enlarged to it
MIN_TEXT = 60          # a PDF page with fewer letters and digits than this is a scan
MAX_PAGES = 12


class ReadError(Exception):
    """The file can't be read, with a plain reason."""


# ---- masking ---------------------------------------------------------------------------------------------------------

_DIGITS = re.compile(r"(?<![\d+])\d(?:[ \t\-]?\d){8,}(?!\d)")
# Twelve digits in fours, however OCR spaced or dotted them (an Aadhaar number is printed in fours).
_FOURS = re.compile(r"(?<![\d+])\d{4}(?:[ \t.\-]{0,3}\d{4}){2,}(?!\d)")
_PAN = re.compile(r"(?<![A-Z0-9])[A-Z]{5}[ ]?\d{3}\d[A-Z](?![A-Z0-9])")
_PASSPORT = re.compile(r"(?<![A-Z0-9])[A-PR-WYZ][ -]?[0-9]{7}(?![A-Z0-9])")
_PHONE_WORD = re.compile(r"\b(mob(ile)?|phone|ph|contact|cell|whats\s?app|tel|call)\b|मोबाइल|फोन", re.I)


def _is_phone(digits, line):
    """A mobile number is not an identity number: 10 digits, or 91 or 0 before them."""
    if len(digits) == 10:
        return digits[0] in "6789"
    if len(digits) == 11:
        return digits[0] == "0" and digits[1] in "6789"
    if len(digits) == 12:
        return digits.startswith("91") and digits[2] in "6789" and bool(_PHONE_WORD.search(line))
    if len(digits) in (20, 22, 24):   # two mobile numbers side by side
        return bool(_PHONE_WORD.search(line))
    return False


def _mask_digits(match, line):
    written = match.group(0)
    digits = re.sub(r"\D", "", written)
    if _is_phone(digits, line):
        return written
    if re.fullmatch(r"(?:(?:19|20)\d\d[ \t.\-]{1,3}){2,}(?:19|20)\d\d", written):   # a row of years
        return written
    return "XXXX XXXX " + digits[-4:]


# Twelve digits however OCR split them (dd - ddd - ddddddd): cut when they pass Aadhaar's own check.
_ANY12 = re.compile(r"(?<![\d+])\d(?:[ \t.\-]{0,3}\d){11}(?!\d)")


def _mask_any12(match):
    digits = re.sub(r"\D", "", match.group(0))
    if digits[0] in "01" or not verhoeff_ok(digits):
        return match.group(0)
    return "XXXX XXXX " + digits[-4:]


def mask(text):
    """Every long number that could identify a person is cut to its last four characters."""
    out = []
    for line in text.split("\n"):
        before = None
        while line != before:   # cutting one number can leave its neighbours looking like another
            before = line
            line = _FOURS.sub(lambda m: _mask_digits(m, before), line)
            line = _DIGITS.sub(lambda m: _mask_digits(m, before), line)
            line = _ANY12.sub(_mask_any12, line)
        line = _PAN.sub(lambda m: "XXXXXX" + m.group(0)[-4:], line)
        line = _PASSPORT.sub(lambda m: "XXXX" + m.group(0)[-4:], line)
        out.append(line)
    return "\n".join(out)


# ---- what the numbers prove, read before masking ---------------------------------------------------------------------

_VERHOEFF_D = [[0, 1, 2, 3, 4, 5, 6, 7, 8, 9], [1, 2, 3, 4, 0, 6, 7, 8, 9, 5], [2, 3, 4, 0, 1, 7, 8, 9, 5, 6],
               [3, 4, 0, 1, 2, 8, 9, 5, 6, 7], [4, 0, 1, 2, 3, 9, 5, 6, 7, 8], [5, 9, 8, 7, 6, 0, 4, 3, 2, 1],
               [6, 5, 9, 8, 7, 1, 0, 4, 3, 2], [7, 6, 5, 9, 8, 2, 1, 0, 4, 3], [8, 7, 6, 5, 9, 3, 2, 1, 0, 4],
               [9, 8, 7, 6, 5, 4, 3, 2, 1, 0]]
_VERHOEFF_P = [[0, 1, 2, 3, 4, 5, 6, 7, 8, 9], [1, 5, 7, 6, 2, 8, 3, 0, 9, 4], [5, 8, 0, 3, 7, 9, 6, 1, 4, 2],
               [8, 9, 1, 6, 0, 4, 3, 5, 2, 7], [9, 4, 5, 3, 1, 2, 6, 8, 7, 0], [4, 2, 8, 6, 5, 7, 3, 9, 0, 1],
               [2, 7, 9, 3, 8, 0, 6, 4, 1, 5], [7, 0, 4, 6, 9, 1, 3, 2, 5, 8]]


def verhoeff_ok(digits):
    """Aadhaar's last digit is a Verhoeff check digit: a misread digit or two swapped ones fail it."""
    check = 0
    for i, d in enumerate(reversed(digits)):
        check = _VERHOEFF_D[check][_VERHOEFF_P[i % 8][int(d)]]
    return check == 0


def _mrz_value(c):
    return int(c) if c.isdigit() else 0 if c == "<" else ord(c) - 55


def mrz_check(field, digit):
    return sum(_mrz_value(c) * (7, 3, 1)[i % 3] for i, c in enumerate(field)) % 10 == int(digit)


def _mrz_date(yymmdd, past):
    yy, mm, dd = int(yymmdd[:2]), int(yymmdd[2:4]), int(yymmdd[4:])
    year = 2000 + yy if not past or 2000 + yy <= dt.date.today().year else 1900 + yy
    try:
        return dt.date(year, mm, dd).isoformat()
    except ValueError:
        return None


_MRZ2 = re.compile(r"([A-Z0-9<]{9})([0-9])([A-Z<]{3})([0-9]{6})([0-9])([MF<])([0-9]{6})([0-9])")
_MRZ1 = re.compile(r"P[A-Z<]([A-Z<]{3})([A-Z]+(?:<[A-Z]+)*)<<([A-Z]+(?:<[A-Z]+)*)")


def facts_of(raw):
    """What the unmasked text proves, keeping only last fours, dates, sex and names."""
    facts = []
    lines = raw.split("\n")
    for line in lines:
        if re.search(r"\bVID\b", line, re.I):    # Aadhaar's 16-digit virtual ID is not the number
            continue
        for m in _FOURS.finditer(line):
            digits = re.sub(r"\D", "", m.group(0))
            if len(digits) == 12 and digits[0] not in "01" and verhoeff_ok(digits):
                facts.append({"kind": "aadhaar", "last4": digits[-4:], "checked": True})
    squeezed = [re.sub(r"\s+", "", line.upper().replace("«", "<")) for line in lines]
    for i, line in enumerate(squeezed):
        m = _MRZ2.search(line)
        if not m or not ("<" in line and len(line) >= 30):
            continue
        number, n_check, nation, born, b_check, sex, expiry, e_check = m.groups()
        fact = {"kind": "passport", "last4": number.replace("<", "")[-4:], "checked": mrz_check(number, n_check),
                "nationality": nation.replace("<", "")}
        if mrz_check(born, b_check) and _mrz_date(born, past=True):
            fact["dateOfBirth"] = _mrz_date(born, past=True)
        if mrz_check(expiry, e_check) and _mrz_date(expiry, past=False):
            fact["expiryDate"] = _mrz_date(expiry, past=False)
        if sex in "MF":
            fact["sex"] = "Male" if sex == "M" else "Female"
        top = _MRZ1.search(squeezed[i - 1]) if i else None
        if top:
            fact["surname"] = top.group(2).replace("<", " ").title()
            fact["given"] = top.group(3).replace("<", " ").title()
        facts.append(fact)
    for m in re.finditer(r"(?<![A-Z0-9])[A-Z]{3}[PCHFATBLJG][A-Z]\d{4}[A-Z](?![A-Z0-9])", raw):
        facts.append({"kind": "pan", "last4": m.group(0)[-4:], "checked": False, "person": m.group(0)[3] == "P"})
    return facts


_KINDS = (
    ("cv", r"curriculum\s*vitae|\bresume\b|\bbio[\s-]?data\b"),
    ("passport", r"republic\s+of\s+india.{0,80}passport|passport.{0,80}republic\s+of\s+india|P<IND"),
    ("aadhaar", r"unique\s+identification\s+authority|\buidai\b|aadhaar|आधार|enrol?ment\s+no|मेरा\s+आधार"),
    ("pan", r"income\s*tax\s*department|permanent\s*account\s*number|आयकर\s*विभाग"),
    ("certificate", r"certificate|certify|\bwpq\b|welder\s*(?:performance\s*)?qualification|\bibr\b|trade\s*test"),
    ("bank", r"\bbank\b|\bifsc\b|passbook|account\s*holder"),
    ("cv", r"work\s*experience|declaration|personal\s*details|career\s*objective|\bobjective\b"),
)


def page_kind(text, facts):
    """What a page is, from its words and its facts. A CV that quotes an Aadhaar number is still a CV."""
    if any(f["kind"] == "passport" for f in facts) and not re.search(_KINDS[0][1], text, re.I):
        return "passport"
    for kind, words in _KINDS:
        if re.search(words, text, re.I | re.S):
            if kind == "aadhaar" and len(text) > 1500 and not re.search(r"uidai|unique\s+identification", text, re.I):
                continue    # a long page that only mentions Aadhaar is not the card
            return kind
    return "other"


# ---- Tesseract -------------------------------------------------------------------------------------------------------

def find_tesseract():
    """The tesseract program, or None."""
    candidates = [os.environ.get("TESSERACT_EXE"), shutil.which("tesseract"),
                  r"C:\Program Files\Tesseract-OCR\tesseract.exe"]
    local = os.environ.get("LOCALAPPDATA")
    if local:
        candidates.append(str(Path(local) / "Programs" / "Tesseract-OCR" / "tesseract.exe"))
    return next((c for c in candidates if c and Path(c).is_file()), None)


def tesseract_languages(exe):
    done = subprocess.run([exe, "--list-langs"], capture_output=True, timeout=60, **_quiet())
    return {line.strip() for line in done.stdout.decode("utf-8", "replace").splitlines()[1:] if line.strip()}


def _quiet():
    return {"creationflags": subprocess.CREATE_NO_WINDOW} if os.name == "nt" else {}


def _from_tsv(tsv):
    """Tesseract's word table to (lines of text, the mean confidence 0 to 100 of the words, one box per line)."""
    lines, boxes, confidences, key, words, box = [], [], [], None, [], None
    for row in tsv.splitlines()[1:]:
        cells = row.split("\t")
        if len(cells) < 12 or cells[0] != "5" or not cells[11].strip():
            continue
        here = tuple(cells[1:5])
        if here != key and words:
            lines.append(" ".join(words))
            boxes.append(box)
            words, box = [], None
        key = here
        words.append(cells[11].strip())
        confidences.append(float(cells[10]))
        left, top, width, height = (int(c) for c in cells[6:10])
        box = [left, top, left + width, top + height] if box is None else \
            [min(box[0], left), min(box[1], top), max(box[2], left + width), max(box[3], top + height)]
    if words:
        lines.append(" ".join(words))
        boxes.append(box)
    return "\n".join(lines), round(sum(confidences) / len(confidences)) if confidences else 0, boxes


def _tesseract(path, exe, *args, timeout=240):
    done = subprocess.run([exe, str(path), "stdout", *args], capture_output=True, timeout=timeout,
                          env={**os.environ, "OMP_THREAD_LIMIT": "1"}, **_quiet())
    return done.stdout.decode("utf-8", "replace") if done.returncode == 0 else ""


def orientation(path, exe):
    """(degrees to turn the picture clockwise, script) from Tesseract's orientation check, or (0, None) if unsure."""
    out = _tesseract(path, exe, "--psm", "0", "-l", "osd", timeout=60)
    found = dict(line.split(":", 1) for line in out.splitlines() if ":" in line)
    try:
        turn, sure_of_turn = int(found.get("Rotate", "0")), float(found.get("Orientation confidence", "0"))
        script, sure_of_script = found.get("Script", "").strip() or None, float(found.get("Script confidence", "0"))
    except ValueError:
        return 0, None
    return (turn if turn in (90, 180, 270) and sure_of_turn >= 2 else 0), (script if sure_of_script >= 1 else None)


def language_for(script, lang):
    """English alone on a Latin page (Hindi there reads noise into words); Hindi too on a Devanagari one."""
    parts = lang.split("+")
    if script == "Latin" and "eng" in parts:
        return "eng"
    if script == "Devanagari" and "hin" in parts:
        return "hin+eng" if "eng" in parts else "hin"
    return lang


def ocr_image(path, exe, lang, script=None):
    """(text, confidence, boxes) of one upright picture. A poor reading is tried again with adaptive thresholding,
    and a still poor one with Tesseract's own page analysis; the most confident reading wins."""
    lang = language_for(script, lang)

    def run(*extra):
        return _from_tsv(_tesseract(path, exe, "-l", lang, *extra, "tsv"))

    best = run("--psm", "3")
    if best[1] < 70:
        best = max(best, run("--psm", "3", "-c", "thresholding_method=2"), key=lambda r: r[1])
    if best[1] < 50:
        best = max(best, run("--psm", "1"), key=lambda r: r[1])
    return best


def ocr_many(renders, exe, lang, work, rapid=None):
    """Reads pictures drawn by `render(rotation)` (pypdfium2 bitmaps): each drawn once, checked for orientation,
    drawn again upright if needed, then read by Tesseract, or by `rapid(picture)` (the second engine, ocr_rapid.read)
    when given. pdfium is not thread-safe, so only Tesseract runs in parallel.
    Returns [{"text", "confidence", "boxes", "turned", "script"}]."""
    pictures = []
    for n, render in enumerate(renders):
        pictures.append(Path(work) / f"picture{n}.pgm")
        _save_pgm(render(0), pictures[-1])
    workers = max(1, os.cpu_count() or 2)
    with ThreadPoolExecutor(max_workers=workers) as pool:
        turns = list(pool.map(lambda p: orientation(p, exe), pictures))
    for render, picture, (turned, _) in zip(renders, pictures, turns):
        if turned:
            _save_pgm(render(turned), picture)
    if rapid:   # ONNX Runtime uses every core by itself
        reads = [rapid(picture) for picture in pictures]
    else:
        with ThreadPoolExecutor(max_workers=workers) as pool:
            reads = list(pool.map(lambda pt: ocr_image(pt[0], exe, lang, pt[1][1]), zip(pictures, turns)))
    for picture in pictures:
        picture.unlink()
    return [{"text": text, "confidence": confidence, "boxes": boxes, "turned": turned, "script": script}
            for (text, confidence, boxes), (turned, script) in zip(reads, turns)]


def _jpeg_render(path, pdfium):
    """A JPEG photo drawn through pypdfium2, so it can be turned and enlarged without another library. A photo
    smaller than SMALL_SIDE is enlarged to it (Tesseract reads small letters badly); a huge one is cut to MAX_SIDE."""
    document = pdfium.PdfDocument.new()
    image = pdfium.PdfImage.new(document)
    image.load_jpeg(str(path), inline=True)
    width, height = image.get_px_size()
    page = document.new_page(width, height)
    image.set_matrix(pdfium.PdfMatrix().scale(width, height))
    page.insert_obj(image)
    page.gen_content()
    longest = max(width, height, 1)
    scale = SMALL_SIDE / longest if longest < SMALL_SIDE else min(1.0, MAX_SIDE / longest)
    return document, lambda rotation: page.render(scale=scale, rotation=rotation, grayscale=True)


# ---- the file types --------------------------------------------------------------------------------------------------

def _save_pgm(bitmap, path):
    """A grey page picture as PGM, which Tesseract reads and the standard library can write."""
    width, height, stride = bitmap.width, bitmap.height, bitmap.stride
    raw = bytes(bitmap.buffer)
    with open(path, "wb") as f:
        f.write(f"P5\n{width} {height}\n255\n".encode("ascii"))
        for y in range(height):
            f.write(raw[y * stride:y * stride + width])


def _pdf_pages(path, exe, lang, max_pages, work, rapid=None):
    try:
        import pypdfium2 as pdfium
    except ImportError:
        raise ReadError("PDF files need pypdfium2: python -m pip install --require-hashes -r requirements-reader.txt")
    try:
        document = pdfium.PdfDocument(str(path))
        count = len(document)
    except pdfium.PdfiumError as error:
        raise ReadError(f"not a PDF that can be opened ({error})")
    pages, scans, opened = [], [], []

    def drawer(page, scale):
        return lambda rotation: page.render(scale=scale, rotation=rotation, grayscale=True)

    for number in range(min(count, max_pages)):
        page = document[number]
        opened.append(page)
        textpage = page.get_textpage()
        text = textpage.get_text_bounded().replace("\r\n", "\n").replace("\r", "\n")
        textpage.close()
        if len(re.findall(r"\w", text)) >= MIN_TEXT:
            pages.append({"text": text, "source": "text", "confidence": 100})
        else:
            width, height = page.get_size()
            pages.append({"text": "", "source": "ocr", "confidence": 0})
            scans.append((number, drawer(page, min(DPI / 72, MAX_SIDE / max(width, height, 1)))))
    try:
        if scans:
            if not exe:
                raise ReadError("a scanned PDF needs Tesseract, which was not found")
            for (number, _), read in zip(scans, ocr_many([draw for _, draw in scans], exe, lang, work, rapid)):
                pages[number].update(source="ocr", **read)
    finally:
        for page in opened:
            page.close()
        document.close()
    return pages, count


_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _docx_text(path):
    try:
        with zipfile.ZipFile(path) as z:
            if z.getinfo("word/document.xml").file_size > 20_000_000:
                raise ReadError("the Word file is too large")
            body = z.read("word/document.xml")
    except (zipfile.BadZipFile, KeyError):
        raise ReadError("not a Word .docx file")
    if b"<!DOCTYPE" in body[:2000]:
        raise ReadError("not a Word .docx file")
    root = ElementTree.fromstring(body)

    def words(element):
        out = []
        for node in element.iter():
            if node.tag == _W + "t":
                out.append(node.text or "")
            elif node.tag in (_W + "tab", _W + "br"):
                out.append(" ")
        return "".join(out).strip()

    lines = []

    def walk(element):
        for child in element:
            if child.tag == _W + "tr":   # one table row is one line, its cells apart
                cells = [words(c) for c in child.findall(_W + "tc")]
                lines.append(" : ".join(c for c in cells if c and c != ":"))
            elif child.tag == _W + "p":
                lines.append(words(child))
            else:
                walk(child)

    walk(root)
    return "\n".join(line for line in lines if line)


def _photo(path, exe, lang, work, rapid=None):
    if not exe:
        raise ReadError("a photo needs Tesseract, which was not found")
    if path.suffix.lower() in (".jpg", ".jpeg"):
        try:
            import pypdfium2 as pdfium
        except ImportError:
            pdfium = None
        if pdfium:
            try:
                document, draw = _jpeg_render(path, pdfium)
            except Exception:   # a JPEG pdfium can't take (CMYK, broken): Tesseract reads the file itself
                document = None
            if document:
                try:
                    return {"source": "ocr", **ocr_many([draw], exe, lang, work, rapid)[0]}
                finally:
                    document.close()
    turned, script = orientation(path, exe)
    text, confidence, boxes = rapid(path) if rapid else ocr_image(path, exe, lang, script)
    return {"text": text, "source": "ocr", "confidence": confidence, "boxes": boxes if not turned else None,
            "turned": 0, "script": script}


def read_file(path, exe=None, lang="eng", max_pages=MAX_PAGES, rapid=None):
    """{"pages": [{"text", "source", "confidence", "kind", "facts", ...}], "pageCount": n}, the text masked.
    `rapid` (ocr_rapid.read) reads the scans and photos instead of Tesseract, which still turns them upright.
    Raises ReadError."""
    path = Path(path)
    kind = path.suffix.lower()
    if kind not in SUPPORTED:
        raise ReadError(f"a {kind or 'nameless'} file is not read")
    with tempfile.TemporaryDirectory(prefix="cvread-") as work:   # the page pictures are deleted at once
        if kind == ".docx":
            pages, count = [{"text": _docx_text(path), "source": "text", "confidence": 100}], 1
        elif kind == ".txt":
            pages, count = [{"text": path.read_text(encoding="utf-8", errors="replace"), "source": "text",
                             "confidence": 100}], 1
        elif kind == ".pdf":
            pages, count = _pdf_pages(path, exe, lang, max_pages, work, rapid)
        else:
            pages, count = [_photo(path, exe, lang, work, rapid)], 1
    for page in pages:
        page["facts"] = facts_of(page["text"])
        page["text"] = mask(page["text"])
        if page.get("boxes") is not None and len(page["boxes"]) != page["text"].count("\n") + 1:
            page["boxes"] = None   # never a box beside the wrong line
        page["kind"] = page_kind(page["text"], page["facts"])
    return {"pages": pages, "pageCount": count}
