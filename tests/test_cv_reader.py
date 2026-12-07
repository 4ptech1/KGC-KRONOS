"""The CV reader (D148): reader/cv_text.py, cv_fields.py and cv_read.py.

Every person, number and company here is invented. The PDF tests need pypdfium2 (requirements-reader.txt), and the
scan test needs Tesseract too; a machine without them skips those tests.
"""
import contextlib
import io
import json
import os
import sys
import tempfile
import unittest
import zipfile
import zlib
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "reader"))

import cv_fields
import cv_read
import cv_text

try:
    import pypdfium2
except ImportError:
    pypdfium2 = None

CV = """CURRICULUM VITAE
Name: SAMPLE KUMAR TESTER
Father's Name: Invented Parent
Post Applied For: TIG + ARC Welder (6G)
Mobile No: +91 90000 12345
Email: sample@example.invalid
Permanent Address: Village - Demopur, PO - Mockgaon,
Dist - Testabad, Uttar Pradesh - 999001
Date of Birth: 05/03/1991
Gender: Male
Passport No: K1234567
Date of Expiry: 14-02-2031 ECNR
Aadhaar No: 2345 6789 0123
Welding processes: GTAW, SMAW. Positions 2G, 6G. Materials CS and SS pipe.
Work Experience
Invented Heavy Engineering Pvt Ltd, Welder, Jan 2019 to Mar 2022
Mock Fabricators LLC Dubai, TIG Welder, 04/2022 - Present
Declaration: all of the above is made up for a test.
"""


def pages(text, source="text", confidence=100):
    return [{"text": cv_text.mask(text), "source": source, "confidence": confidence}]


def pdf(objects):
    """A minimal PDF from its object bodies (1-based, the first is the catalog)."""
    out, offsets = bytearray(b"%PDF-1.4\n"), []
    for number, body in enumerate(objects, start=1):
        offsets.append(len(out))
        out += f"{number} 0 obj\n".encode() + body + b"\nendobj\n"
    xref = len(out)
    out += f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode()
    out += b"".join(f"{o:010d} 00000 n \n".encode() for o in offsets)
    out += f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode()
    return bytes(out)


def stream(data, extra=b""):
    return b"<< /Length %d %s>>\nstream\n" % (len(data), extra) + data + b"\nendstream"


def text_pdf(lines, size=14):
    drawn = b"BT /F1 %d Tf %d TL 50 780 Td " % (size, size + 8)
    drawn += b"".join(b"(%s) Tj T* " % line.replace("(", r"\(").replace(")", r"\)").encode("latin-1") for line in lines)
    return pdf([b"<< /Type /Catalog /Pages 2 0 R >>", b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
                b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R "
                b"/Resources << /Font << /F1 5 0 R >> >> >>",
                stream(drawn + b"ET"), b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"])


def scanned_pdf(source_pdf):
    """The same page as a picture only, as a scanner makes it."""
    document = pypdfium2.PdfDocument(source_pdf)
    bitmap = document[0].render(scale=3, grayscale=True)
    width, height, stride = bitmap.width, bitmap.height, bitmap.stride
    raw = bytes(bitmap.buffer)
    grey = b"".join(raw[y * stride:y * stride + width] for y in range(height))
    document.close()
    image = stream(zlib.compress(grey), b"/Type /XObject /Subtype /Image /Width %d /Height %d /ColorSpace /DeviceGray "
                   b"/BitsPerComponent 8 /Filter /FlateDecode " % (width, height))
    return pdf([b"<< /Type /Catalog /Pages 2 0 R >>", b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
                b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R "
                b"/Resources << /XObject << /I 5 0 R >> >> >>", stream(b"q 595 0 0 842 0 0 cm /I Do Q"), image])


class Masking(unittest.TestCase):
    def test_identity_numbers_keep_only_four_characters(self):
        for written, kept in (("Aadhaar 2345 6789 0123", "Aadhaar XXXX XXXX 0123"),
                              ("234567890123", "XXXX XXXX 0123"),
                              ("2345-6789-0123", "XXXX XXXX 0123"),
                              ("A/c 123456789012345", "A/c XXXX XXXX 2345"),
                              ("PAN ABCDE1234F", "PAN XXXXXX234F"),
                              ("Passport K1234567", "Passport XXXX4567")):
            self.assertEqual(cv_text.mask(written), kept, written)

    def test_numbers_ocr_glued_or_dotted_are_masked_too(self):
        # Invented numbers, written the ways scans came out: touching a word, split by dots or wide gaps.
        for written in ("No123456789012", "123456789012Male", "1234.56789012", "1234 .5678. 9012",
                        "1234   5678   9012"):
            out = cv_text.mask(written)
            self.assertIn("XXXX XXXX 9012", out, written)
            self.assertNotIn("5678", out, written)

    def test_long_runs_are_masked_in_one_go(self):
        for written in ("1234567890123456789012345", "1234.5678.9012 34567", "1234 5678 9012 3456 7890 1234 5678"):
            out = cv_text.mask(written)
            self.assertEqual(cv_text.mask(out), out, written)
            self.assertNotRegex(out, r"\d{5}|\d{4}[ .]\d{4}", written)

    def test_phones_dates_and_years_stay(self):
        for kept in ("9000012345", "+91 90000 12345", "Mob: 919000012345", "09000012345", "05/03/1991",
                     "01-04-2019 - 31-03-2021", "PIN 999001", "2019 2020 2021"):
            self.assertEqual(cv_text.mask(kept), kept)


class Fields(unittest.TestCase):
    def setUp(self):
        self.result = cv_fields.extract(pages(CV))
        self.cv = self.result["bfCv"]
        self.sure = self.result["fields"]

    def test_personal_details(self):
        p = self.cv["personal"]
        self.assertEqual((p["firstName"], p["lastName"], p["dateOfBirth"], p["gender"]),
                         ("Sample Kumar", "Tester", "1991-03-05", "Male"))
        a = p["permanentAddress"]
        self.assertEqual((a["locality"], a["postOffice"], a["district"], a["state"], a["pincode"]),
                         ("Demopur", "Mockgaon", "Testabad", "Uttar Pradesh", "999001"))
        self.assertEqual(self.sure["personal.firstName"], "high")
        self.assertEqual(self.result["mobile"], "9000012345")

    def test_ids_keep_four_characters_only(self):
        ids = {i["type"]: i for i in self.cv["ids"]}
        self.assertEqual(ids["Aadhaar"]["last4"], "0123")
        self.assertEqual((ids["Passport"]["last4"], ids["Passport"]["expiryDate"], ids["Passport"]["emigration"]),
                         ("4567", "2031-02-14", "ECNR"))
        self.assertNotIn("234567890123", json.dumps(self.result).replace(" ", ""))

    def test_trade_and_skills(self):
        self.assertEqual(self.cv["trade"], "Welder")
        self.assertEqual(self.cv["skills"]["processes"]["picked"], ["GTAW", "SMAW"])
        self.assertEqual(self.cv["skills"]["positions"]["picked"], ["2G", "6G"])
        self.assertEqual(self.cv["skills"]["materials"]["picked"], ["Carbon steel", "Stainless steel"])
        self.assertIn("Pipe", self.cv["skills"]["platePipe"]["picked"])

    def test_jobs_are_marked_unsure(self):
        jobs = self.cv["experience"]["jobs"]
        self.assertEqual([(j["start"], j.get("end"), j["country"]) for j in jobs],
                         [("2019-01-01", "2022-03-01", ""), ("2022-04-01", None, "UAE")])
        self.assertTrue(jobs[0]["company"].startswith("Invented Heavy Engineering"))
        self.assertEqual(self.sure["experience.jobs.0.company"], "low")

    def test_a_poor_scan_is_never_marked_sure(self):
        result = cv_fields.extract(pages(CV, "ocr", 60))
        self.assertNotIn("high", result["fields"].values())

    def test_what_is_not_there_is_missing_not_guessed(self):
        result = cv_fields.extract(pages("Father's Name: Invented Parent\n" + "I like welding pipes. " * 12))
        self.assertEqual(result["bfCv"]["personal"]["firstName"], "")
        for path in ("personal.firstName", "personal.dateOfBirth", "mobile"):
            self.assertEqual(result["fields"][path], "missing")

    def test_the_name_the_file_repeats_wins_over_another_label(self):
        text = ("Name: Invented Examiner\nTRADE CERTIFICATE\nName: SAMPLE TESTER\n"
                "This certifies that Sample Tester passed a made-up welding test.\n" + "Filler words here. " * 10)
        result = cv_fields.extract(pages(text, "ocr", 95))
        self.assertEqual(result["bfCv"]["personal"]["lastName"], "Tester")
        self.assertEqual(result["fields"]["personal.firstName"], "high")

    def test_a_name_seen_once_on_a_scan_is_not_sure(self):
        result = cv_fields.extract(pages("Name: Sample Tester\n" + "Filler words here. " * 12, "ocr", 95))
        self.assertEqual(result["fields"]["personal.firstName"], "low")

    def test_a_birth_date_below_its_label_or_without_separators(self):
        for written in ("Date of Birth\n:\n05/03/1991", "DOB : 05 03 1991"):
            result = cv_fields.extract(pages(written + "\n" + "Filler words here. " * 12))
            self.assertEqual(result["bfCv"]["personal"].get("dateOfBirth"), "1991-03-05", written)

    def test_a_page_with_next_to_nothing_is_unreadable(self):
        self.assertTrue(cv_fields.extract(pages("~ . 4"))["unreadable"])


class Files(unittest.TestCase):
    def test_a_word_file(self):
        cell = "<w:tc><w:p><w:r><w:t>%s</w:t></w:r></w:p></w:tc>"
        body = ('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
                "<w:p><w:r><w:t>BIO DATA</w:t></w:r></w:p><w:tbl><w:tr>" + cell % "Name" + cell % "Sample Tester" +
                "</w:tr><w:tr>" + cell % "Aadhaar" + cell % "2345 6789 0123" + "</w:tr></w:tbl></w:body></w:document>")
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "cv.docx"
            with zipfile.ZipFile(path, "w") as z:
                z.writestr("word/document.xml", body)
            text = cv_text.read_file(path)["pages"][0]["text"]
        self.assertEqual(text, "BIO DATA\nName : Sample Tester\nAadhaar : XXXX XXXX 0123")

    def test_other_files_are_refused(self):
        with self.assertRaises(cv_text.ReadError):
            cv_text.read_file("cv.exe")

    @unittest.skipUnless(pypdfium2, "pypdfium2 is not installed")
    def test_a_pdf_with_its_own_text(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "cv.pdf"
            path.write_bytes(text_pdf(CV.strip().split("\n")))
            read = cv_text.read_file(path)
        self.assertEqual((read["pageCount"], read["pages"][0]["source"]), (1, "text"))
        self.assertNotIn("2345 6789 0123", read["pages"][0]["text"])
        self.assertEqual(cv_fields.extract(read["pages"])["bfCv"]["personal"]["lastName"], "Tester")

    @unittest.skipUnless(pypdfium2 and cv_text.find_tesseract(), "pypdfium2 or Tesseract is not installed")
    def test_a_scanned_pdf_is_read_by_tesseract(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "scan.pdf"
            path.write_bytes(scanned_pdf(text_pdf(CV.strip().split("\n"))))
            read = cv_text.read_file(path, cv_text.find_tesseract(), "eng")
        self.assertEqual(read["pages"][0]["source"], "ocr")
        result = cv_fields.extract(read["pages"])
        self.assertEqual(result["bfCv"]["personal"]["dateOfBirth"], "1991-03-05")
        self.assertEqual(result["mobile"], "9000012345")
        self.assertIn("6G", result["bfCv"]["skills"]["positions"]["picked"])


class CommandLine(unittest.TestCase):
    def run_main(self, *args):
        with contextlib.redirect_stdout(io.StringIO()):
            return cv_read.main([str(a) for a in args])

    def test_it_never_writes_inside_the_repo(self):
        with self.assertRaises(SystemExit):
            self.run_main("read", "nothing.txt", "--out", ROOT / "reader" / "out")
        self.assertFalse((ROOT / "reader" / "out").exists())

    def test_read_then_score(self):
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            (folder / "one.txt").write_text(CV, encoding="utf-8")
            (folder / "cvs.json").write_text(json.dumps({"w1": [str(folder / "one.txt")]}), encoding="utf-8")
            out = folder / "out"
            self.assertEqual(self.run_main("read", "--manifest", folder / "cvs.json", "--out", out), 0)
            drafts = json.loads((out / "drafts.json").read_text(encoding="utf-8"))
            self.assertEqual(drafts["w1"]["extraction"]["engine"], "KRONOS CV reader")
            kept = "".join(p.read_text(encoding="utf-8") for p in (out / "text").iterdir())
            self.assertNotIn("2345 6789 0123", kept)
            key = {"w1": {"name": "Tester Sample Kumar", "dateOfBirth": "1991-03-06", "mobile": "9000012345",
                          "processes": ["SMAW", "GTAW"], "aadhaarLast4": "0123"}}
            rows = {r[1]: r[4] for r in cv_read.score_rows(drafts, key)}
            self.assertEqual(rows, {"name": "right", "dateOfBirth": "WRONG, marked sure", "mobile": "right",
                                    "processes": "right", "aadhaarLast4": "right"})

    def test_a_file_that_cannot_be_read_gives_exit_1(self):
        with tempfile.TemporaryDirectory() as folder:
            bad = Path(folder) / "cv.docx"
            bad.write_text("not a Word file", encoding="utf-8")
            self.assertEqual(self.run_main("read", bad, "--out", Path(folder) / "out"), 1)


if __name__ == "__main__":
    unittest.main()
