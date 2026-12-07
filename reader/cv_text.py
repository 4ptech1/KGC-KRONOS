"""A CV file to text (D148): PDF, photo, Word or plain text, with identity numbers masked.

A PDF page that carries its own text is read from it. A scanned page, or a photo, goes to Tesseract on this PC.
Nothing leaves the computer. `read_file` masks Aadhaar, PAN, passport and account numbers to their last four
characters before it returns, so no caller can write a full one.

pypdfium2 (requirements-reader.txt) is needed for PDFs, Tesseract 5 for scans and photos; Word and text files need
neither.
"""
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


def mask(text):
    """Every long number that could identify a person is cut to its last four characters."""
    out = []
    for line in text.split("\n"):
        before = None
        while line != before:   # cutting one number can leave its neighbours looking like another
            before = line
            line = _FOURS.sub(lambda m: _mask_digits(m, before), line)
            line = _DIGITS.sub(lambda m: _mask_digits(m, before), line)
        line = _PAN.sub(lambda m: "XXXXXX" + m.group(0)[-4:], line)
        line = _PASSPORT.sub(lambda m: "XXXX" + m.group(0)[-4:], line)
        out.append(line)
    return "\n".join(out)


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
    """Tesseract's word table to lines of text, and the mean confidence (0 to 100) of the words."""
    lines, confidences, key, words = [], [], None, []
    for row in tsv.splitlines()[1:]:
        cells = row.split("\t")
        if len(cells) < 12 or cells[0] != "5" or not cells[11].strip():
            continue
        here = tuple(cells[1:5])
        if here != key and words:
            lines.append(" ".join(words))
            words = []
        key = here
        words.append(cells[11].strip())
        confidences.append(float(cells[10]))
    if words:
        lines.append(" ".join(words))
    return "\n".join(lines), round(sum(confidences) / len(confidences)) if confidences else 0


def ocr_image(path, exe, lang):
    """(text, confidence) of one picture. A poor first reading is tried again with turning allowed."""
    def run(psm):
        done = subprocess.run([exe, str(path), "stdout", "-l", lang, "--psm", str(psm), "tsv"], capture_output=True,
                              timeout=240, env={**os.environ, "OMP_THREAD_LIMIT": "1"}, **_quiet())
        if done.returncode != 0:
            return "", 0
        return _from_tsv(done.stdout.decode("utf-8", "replace"))

    text, confidence = run(3)
    if confidence < 50:
        turned_text, turned_confidence = run(1)
        if turned_confidence > confidence:
            return turned_text, turned_confidence
    return text, confidence


# ---- the file types --------------------------------------------------------------------------------------------------

def _save_pgm(bitmap, path):
    """A grey page picture as PGM, which Tesseract reads and the standard library can write."""
    width, height, stride = bitmap.width, bitmap.height, bitmap.stride
    raw = bytes(bitmap.buffer)
    with open(path, "wb") as f:
        f.write(f"P5\n{width} {height}\n255\n".encode("ascii"))
        for y in range(height):
            f.write(raw[y * stride:y * stride + width])


def _pdf_pages(path, exe, lang, max_pages, work):
    try:
        import pypdfium2 as pdfium
    except ImportError:
        raise ReadError("PDF files need pypdfium2: python -m pip install --require-hashes -r requirements-reader.txt")
    try:
        document = pdfium.PdfDocument(str(path))
        count = len(document)
    except pdfium.PdfiumError as error:
        raise ReadError(f"not a PDF that can be opened ({error})")
    pages, scans = [], []
    for number in range(min(count, max_pages)):
        page = document[number]
        textpage = page.get_textpage()
        text = textpage.get_text_bounded().replace("\r\n", "\n").replace("\r", "\n")
        textpage.close()
        if len(re.findall(r"\w", text)) >= MIN_TEXT:
            pages.append({"text": text, "source": "text", "confidence": 100})
        else:
            width, height = page.get_size()
            scale = min(DPI / 72, MAX_SIDE / max(width, height, 1))
            picture = Path(work) / f"page{number}.pgm"
            _save_pgm(page.render(scale=scale, grayscale=True), picture)
            pages.append({"text": "", "source": "ocr", "confidence": 0})
            scans.append((number, picture))
        page.close()
    document.close()
    if scans:
        if not exe:
            raise ReadError("a scanned PDF needs Tesseract, which was not found")
        with ThreadPoolExecutor(max_workers=max(1, (os.cpu_count() or 2))) as pool:
            for (number, _), (text, confidence) in zip(scans, pool.map(lambda s: ocr_image(s[1], exe, lang), scans)):
                pages[number].update(text=text, confidence=confidence)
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


def read_file(path, exe=None, lang="eng", max_pages=MAX_PAGES):
    """{"pages": [{"text", "source", "confidence"}], "pageCount": n}, the text masked. Raises ReadError."""
    path = Path(path)
    kind = path.suffix.lower()
    if kind not in SUPPORTED:
        raise ReadError(f"a {kind or 'nameless'} file is not read")
    if kind == ".docx":
        pages, count = [{"text": _docx_text(path), "source": "text", "confidence": 100}], 1
    elif kind == ".txt":
        pages, count = [{"text": path.read_text(encoding="utf-8", errors="replace"), "source": "text",
                         "confidence": 100}], 1
    elif kind == ".pdf":
        with tempfile.TemporaryDirectory(prefix="cvread-") as work:   # the page pictures are deleted at once
            pages, count = _pdf_pages(path, exe, lang, max_pages, work)
    else:
        if not exe:
            raise ReadError("a photo needs Tesseract, which was not found")
        text, confidence = ocr_image(path, exe, lang)
        pages, count = [{"text": text, "source": "ocr", "confidence": confidence}], 1
    for page in pages:
        page["text"] = mask(page["text"])
    return {"pages": pages, "pageCount": count}
