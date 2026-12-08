"""The CV reader (D149): reader/cv_text.py, cv_fields.py and cv_read.py.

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
import ocr_rapid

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


# An invented Aadhaar card and passport page. 2345 6789 0124 passes the Verhoeff check (CV's 0123 does not); the
# passport's machine-readable line has right check digits for K1234567, 05-03-1991 and 14-02-2031.
ID_CARD = """GOVERNMENT OF INDIA
Sample Kumar Tester
DOB: 05/03/1991
MALE
2345 6789 0124
Unique Identification Authority of India"""
PASSPORT = """REPUBLIC OF INDIA PASSPORT
P<INDTESTER<<SAMPLE<KUMAR<<<<<<<<<<<<<<<<<<<<
K1234567<6IND9103052M3102145<<<<<<<<<<<<<<00"""


def pages(text, source="text", confidence=100):
    return [{"text": cv_text.mask(text), "source": source, "confidence": confidence}]


def document(text, from_cv=True, source="text", confidence=100):
    """A page as read_file gives it: facts noted before masking, then its kind."""
    facts = cv_text.facts_of(text)
    masked = cv_text.mask(text)
    return {"text": masked, "source": source, "confidence": confidence, "facts": facts, "fromCv": from_cv,
            "kind": cv_text.page_kind(masked, facts)}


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


def scanned_pdf(source_pdf, rotation=0):
    """The same page as a picture only, as a scanner makes it; turned by `rotation` degrees when fed in sideways."""
    document = pypdfium2.PdfDocument(source_pdf)
    bitmap = document[0].render(scale=3, grayscale=True, rotation=rotation)
    width, height, stride = bitmap.width, bitmap.height, bitmap.stride
    raw = bytes(bitmap.buffer)
    grey = b"".join(raw[y * stride:y * stride + width] for y in range(height))
    document.close()
    image = stream(zlib.compress(grey), b"/Type /XObject /Subtype /Image /Width %d /Height %d /ColorSpace /DeviceGray "
                   b"/BitsPerComponent 8 /Filter /FlateDecode " % (width, height))
    w, h = (595, 842) if rotation in (0, 180) else (842, 595)
    return pdf([b"<< /Type /Catalog /Pages 2 0 R >>", b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
                b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 %d %d] /Contents 4 0 R "
                b"/Resources << /XObject << /I 5 0 R >> >> >>" % (w, h), stream(b"q %d 0 0 %d 0 0 cm /I Do Q" % (w, h)),
                image])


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

    def test_a_number_split_oddly_is_masked_when_it_passes_the_aadhaar_check(self):
        # 2345 6789 0124 passes the Verhoeff check; 2345 6789 0123 does not.
        self.assertEqual(cv_text.mask("No 23 - 456 - 7890124"), "No XXXX XXXX 0124")
        self.assertEqual(cv_text.mask("23.45.67 89.01.23"), "23.45.67 89.01.23")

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
        # D150: a CV alone is never sure of who the person is; an ID document that agrees makes it sure.
        self.assertEqual(self.sure["personal.firstName"], "low")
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
        self.assertEqual(result["fields"]["personal.firstName"], "low")   # no ID document agrees (D150)

    def test_a_name_seen_once_on_a_scan_is_not_sure(self):
        result = cv_fields.extract(pages("Name: Sample Tester\n" + "Filler words here. " * 12, "ocr", 95))
        self.assertEqual(result["fields"]["personal.firstName"], "low")

    def test_a_birth_date_below_its_label_or_without_separators(self):
        for written in ("Date of Birth\n:\n05/03/1991", "DOB : 05 03 1991"):
            result = cv_fields.extract(pages(written + "\n" + "Filler words here. " * 12))
            self.assertEqual(result["bfCv"]["personal"].get("dateOfBirth"), "1991-03-05", written)

    def test_a_page_with_next_to_nothing_is_unreadable(self):
        self.assertTrue(cv_fields.extract(pages("~ . 4"))["unreadable"])

    def test_a_birth_date_beside_its_label_on_a_scan(self):
        page = {"text": "Name : Sample Tester\nDate of Birth\nFather's Name : Invented Parent\nMobile : 9000012345\n"
                        "05/03/1991\n" + "Filler words here. " * 12,
                "source": "ocr", "confidence": 90,
                "boxes": [[100, 100, 600, 130], [100, 200, 400, 230], [100, 300, 700, 330], [100, 400, 600, 430],
                          [900, 205, 1100, 228], [100, 900, 1500, 930]]}
        result = cv_fields.extract([page])
        self.assertEqual((result["bfCv"]["personal"]["dateOfBirth"], result["fields"]["personal.dateOfBirth"]),
                         ("1991-03-05", "low"))


class Documents(unittest.TestCase):
    """D150: the worker's other documents check the CV; checked numbers and passport lines make a field sure."""

    def test_checksums(self):
        self.assertTrue(cv_text.verhoeff_ok("234567890124"))
        self.assertFalse(cv_text.verhoeff_ok("234567890123"))
        self.assertFalse(cv_text.verhoeff_ok("234567890142"))   # two digits swapped
        self.assertTrue(cv_text.mrz_check("K1234567<", "6"))
        self.assertFalse(cv_text.mrz_check("K1234561<", "6"))

    def test_facts_keep_only_four_digits(self):
        facts = cv_text.facts_of(ID_CARD + "\n" + PASSPORT + "\nVID : 9123 4567 8901 2345\nPAN ABCPE1234F")
        self.assertEqual([f["kind"] for f in facts], ["aadhaar", "passport", "pan"])
        self.assertEqual(facts[0], {"kind": "aadhaar", "last4": "0124", "checked": True})
        passport = facts[1]
        self.assertEqual((passport["last4"], passport["checked"], passport["dateOfBirth"], passport["expiryDate"],
                          passport["sex"], passport["surname"], passport["given"]),
                         ("4567", True, "1991-03-05", "2031-02-14", "Male", "Tester", "Sample Kumar"))
        self.assertNotIn("23456789", json.dumps(facts))
        self.assertNotIn("1234567", json.dumps(facts))

    def test_page_kinds(self):
        self.assertEqual(document(CV)["kind"], "cv")
        self.assertEqual(document(ID_CARD)["kind"], "aadhaar")
        self.assertEqual(document(PASSPORT)["kind"], "passport")
        self.assertEqual(document("INCOME TAX DEPARTMENT\nPermanent Account Number\nABCPE1234F")["kind"], "pan")
        self.assertEqual(document("This is to certify that Sample Tester passed the trade test")["kind"],
                         "certificate")
        self.assertEqual(document("A made-up note")["kind"], "other")

    def test_the_id_card_makes_the_cv_sure_and_corrects_the_number(self):
        result = cv_fields.extract([document(CV), document(ID_CARD, from_cv=False)])
        sure = result["fields"]
        self.assertEqual([sure[p] for p in ("personal.firstName", "personal.dateOfBirth", "personal.gender",
                                            "ids.Aadhaar.last4")], ["high"] * 4)
        ids = {i["type"]: i["last4"] for i in result["bfCv"]["ids"]}
        self.assertEqual(ids["Aadhaar"], "0124")   # the CV's 0123 fails the check; the card's number passes

    def test_the_passport_line_proves_birth_date_and_number(self):
        cv = CV.replace("Date of Birth: 05/03/1991", "Date of Birth: 06/03/1991")
        result = cv_fields.extract([document(cv), document(PASSPORT, from_cv=False)])
        self.assertEqual(result["bfCv"]["personal"]["dateOfBirth"], "1991-03-05")
        self.assertEqual(result["fields"]["personal.dateOfBirth"], "high")
        self.assertEqual(result["fields"]["ids.Passport.last4"], "high")

    def test_other_documents_never_give_the_cv_fields(self):
        other = document("Name: Invented Examiner\nMobile: 9111111111\nPost applied for: Fitter\n" + "Filler. " * 30,
                         from_cv=False)
        result = cv_fields.extract([document(CV), other])
        self.assertEqual((result["bfCv"]["personal"]["lastName"], result["mobile"], result["bfCv"]["trade"]),
                         ("Tester", "9000012345", "Welder"))

    def test_certificates_are_read_and_always_to_look_at(self):
        wpq = ("WELDER PERFORMANCE QUALIFICATION CERTIFICATE\nCertificate No: MOCK-WPQ/0042\nProcess: GTAW + SMAW\n"
               "Position: 6G Pipe\nDate of Test: 12/01/2024\nValid till: 11/01/2026")
        ibr = "Certificate under the Indian Boiler Regulations\nRegistration No. TB-7788\nDate of issue: 03-02-2023"
        result = cv_fields.extract([document(CV), document(wpq, from_cv=False), document(ibr, from_cv=False)])
        cv, sure = result["bfCv"], result["fields"]
        self.assertEqual((cv["wpqs"][0]["number"], cv["wpqs"][0]["issueDate"], cv["wpqs"][0]["expiryDate"]),
                         ("MOCK-WPQ/0042", "2024-01-12", "2026-01-11"))
        self.assertEqual((cv["wpqs"][0]["details"]["process"], cv["wpqs"][0]["details"]["position"]), ("GTAW", "6G"))
        self.assertEqual((cv["ibrs"][0]["number"], cv["ibrs"][0]["issueDate"]), ("TB-7788", "2023-02-03"))
        self.assertEqual({v for p, v in sure.items() if p.startswith(("wpqs.", "ibrs."))}, {"low"})

    def test_a_card_alone_fills_but_is_not_sure(self):
        cv = "CURRICULUM VITAE\nWelding processes: GTAW, SMAW.\n" + "Filler words here. " * 12
        result = cv_fields.extract([document(cv), document(ID_CARD, from_cv=False)])
        p = result["bfCv"]["personal"]
        self.assertEqual((p["firstName"], p["lastName"], p["dateOfBirth"]), ("Sample Kumar", "Tester", "1991-03-05"))
        self.assertEqual((result["fields"]["personal.firstName"], result["fields"]["personal.dateOfBirth"]),
                         ("low", "low"))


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
        self.assertEqual((read["pages"][0]["kind"], read["pages"][0]["turned"]), ("cv", 0))
        self.assertEqual(len(read["pages"][0]["boxes"]), read["pages"][0]["text"].count("\n") + 1)

    @unittest.skipUnless(pypdfium2 and cv_text.find_tesseract(), "pypdfium2 or Tesseract is not installed")
    def test_a_page_scanned_sideways_is_turned_upright(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "scan.pdf"
            path.write_bytes(scanned_pdf(text_pdf(CV.strip().split("\n")), rotation=90))
            read = cv_text.read_file(path, cv_text.find_tesseract(), "eng+hin")
        self.assertEqual((read["pages"][0]["turned"], read["pages"][0]["script"]), (270, "Latin"))
        self.assertEqual(cv_fields.extract(read["pages"])["mobile"], "9000012345")


class SecondEngine(unittest.TestCase):
    """RapidOCR beside Tesseract (D150): it fills only what the first reading left empty, never as sure."""

    def test_it_fills_only_what_the_first_left_empty_and_never_as_sure(self):
        read = cv_fields.extract(pages(CV))
        first, second = json.loads(json.dumps(read)), json.loads(json.dumps(read))
        first["mobile"], first["fields"]["mobile"] = "", cv_fields.MISSING
        del first["bfCv"]["personal"]["dateOfBirth"]
        first["fields"]["personal.dateOfBirth"] = cv_fields.MISSING
        second["fields"]["mobile"] = cv_fields.HIGH
        second["bfCv"]["personal"]["dateOfBirth"] = "1991-03-06"
        second["bfCv"]["trade"] = "Made Up Trade"
        merged = cv_fields.combine(first, second)
        self.assertEqual((merged["mobile"], merged["fields"]["mobile"]), ("9000012345", cv_fields.LOW))
        self.assertEqual(merged["bfCv"]["personal"]["dateOfBirth"], "1991-03-06")
        self.assertEqual(merged["fields"]["personal.dateOfBirth"], cv_fields.LOW)
        self.assertEqual(merged["bfCv"]["trade"], read["bfCv"]["trade"])
        self.assertEqual(merged["fields"]["trade"], read["fields"]["trade"])
        self.assertEqual(first["mobile"], "")   # the first reading itself is unchanged

    def test_an_unreadable_first_reading_gives_way_unsure(self):
        unreadable = {"bfCv": None, "mobile": "", "fields": {}, "unreadable": True}
        merged = cv_fields.combine(unreadable, cv_fields.extract(pages(CV)))
        self.assertFalse(merged["unreadable"])
        self.assertEqual(merged["mobile"], "9000012345")
        self.assertNotIn(cv_fields.HIGH, merged["fields"].values())
        self.assertEqual(cv_fields.combine(cv_fields.extract(pages(CV)), unreadable), cv_fields.extract(pages(CV)))

    def test_pieces_on_one_row_make_one_line(self):
        def piece(left, top, right, bottom, text, score=0.9):
            return [[[left, top], [right, top], [right, bottom], [left, bottom]], text, score]

        text, confidence, boxes = ocr_rapid._rows([
            piece(140, 12, 260, 30, "05/03/1991"), piece(10, 10, 100, 30, "Date of Birth"),
            piece(10, 50, 90, 70, "Mobile"), piece(900, 52, 1000, 70, "Far column")])
        self.assertEqual(text.split("\n"), ["Date of Birth 05/03/1991", "Mobile", "Far column"])
        self.assertEqual(len(boxes), 3)
        self.assertEqual(boxes[0], [10, 10, 260, 30])
        self.assertEqual(confidence, 90)

    def test_a_check_digit_either_engine_read_is_kept_by_both(self):
        tesseract, rapid = [document(ID_CARD.replace("2345 6789 0124", "2345 6789 O124"))], [document(ID_CARD)]
        self.assertEqual(tesseract[0]["facts"], [])
        cv_read._share_facts(tesseract, rapid)
        self.assertEqual([f["last4"] for f in tesseract[0]["facts"]], ["0124"])

    @unittest.skipUnless(pypdfium2 and cv_text.find_tesseract(), "pypdfium2 or Tesseract is not installed")
    def test_rapidocr_reads_a_scan_and_masks_it(self):
        if not ocr_rapid.engine():
            self.skipTest(f"RapidOCR is not used here: {ocr_rapid.why_not()}")
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "scan.pdf"
            path.write_bytes(scanned_pdf(text_pdf(CV.strip().split("\n")), rotation=90))
            read = cv_text.read_file(path, cv_text.find_tesseract(), "eng", rapid=ocr_rapid.read)
        page = read["pages"][0]
        self.assertEqual(page["turned"], 270)
        self.assertNotIn("2345 6789 0123", page["text"])
        self.assertEqual(len(page["boxes"]), page["text"].count("\n") + 1)
        self.assertEqual(cv_fields.extract(read["pages"])["mobile"], "9000012345")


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
            # D150: name, birth date and ID numbers are sure only when another document or a check digit agrees.
            self.assertEqual(rows, {"name": "right, marked unsure", "dateOfBirth": "wrong, marked unsure",
                                    "mobile": "right", "processes": "right", "aadhaarLast4": "right, marked unsure"})

    def checked_case(self):
        """A draft of CV, and the BF CV a checker saved from it: birth date fixed, a job added, nationality kept."""
        result = cv_fields.extract(pages(CV))
        draft = {"bfCv": result["bfCv"], "mobile": result["mobile"],
                 "extraction": {"fields": result["fields"], "engine": "KRONOS CV reader"}}
        saved = json.loads(json.dumps(result["bfCv"]))
        saved["personal"]["dateOfBirth"] = "1991-03-06"
        saved["personal"]["nationality"] = "Indian"
        saved["trade"] = "Fitter"
        saved["experience"]["jobs"].append({"company": "Made Up Works", "role": "Welder", "city": "",
                                            "country": "India", "start": "2015-01-01", "end": "2018-12-01",
                                            "serviceCertificate": False})
        return draft, {"saved": saved, "mobile": "+91 90000 12345"}

    def test_checked_answers_score_every_field(self):
        draft, record = self.checked_case()
        rows = {r[1]: r[4] for r in cv_read.checked_rows({"w1": draft}, {"w1": record})}
        self.assertEqual(rows["personal.dateOfBirth"], "wrong, marked unsure")
        self.assertEqual(rows["trade"], "WRONG, marked sure")
        self.assertEqual(rows["mobile"], "right")
        self.assertEqual(rows["ids.Aadhaar.last4"], "right, marked unsure")
        self.assertEqual(rows["skills.processes"], "right")
        self.assertNotIn("personal.nationality", rows)
        added = len(record["saved"]["experience"]["jobs"]) - 1
        self.assertEqual(rows[f"experience.jobs.{added}.company"], "missing")
        self.assertEqual(cv_read.group_of("experience.jobs.0.company"), "Jobs")
        self.assertEqual(cv_read.group_of("ids.Passport.last4"), "ID proof")
        self.assertNotIn(None, (cv_read.value_at(record["saved"], p) for p in cv_read.field_paths(record["saved"])))

    def test_halves_are_kept_and_new_workers_are_held_out(self):
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            drafts = folder / "drafts.json"
            drafts.write_text(json.dumps({f"w{n}": {} for n in range(10)}), encoding="utf-8")
            self.assertEqual(self.run_main("split", drafts, "--out", folder / "split.json"), 0)
            first = json.loads((folder / "split.json").read_text(encoding="utf-8"))
            self.assertEqual(sorted(first.values()).count("tune"), 5)
            drafts.write_text(json.dumps({f"w{n}": {} for n in range(14)}), encoding="utf-8")
            self.run_main("split", drafts, "--out", folder / "split.json")
            second = json.loads((folder / "split.json").read_text(encoding="utf-8"))
            self.assertEqual({w: second[w] for w in first}, first)
            self.assertEqual({second[f"w{n}"] for n in range(10, 14)}, {"held"})

    def test_score_with_checked_answers_and_a_half(self):
        draft, record = self.checked_case()
        with tempfile.TemporaryDirectory() as folder:
            folder = Path(folder)
            (folder / "drafts.json").write_text(json.dumps({"w1": draft, "w2": draft}), encoding="utf-8")
            (folder / "checked").mkdir()
            for worker in ("w1", "w2"):
                (folder / "checked" / f"{worker}.json").write_text(json.dumps({"id": worker, **record}),
                                                                    encoding="utf-8")
            (folder / "split.json").write_text(json.dumps({"w1": "tune", "w2": "held"}), encoding="utf-8")
            printed = io.StringIO()
            with contextlib.redirect_stdout(printed):
                code = cv_read.main(["score", str(folder / "drafts.json"), "--checked", str(folder / "checked"),
                                     "--split", str(folder / "split.json"), "--half", "tune",
                                     "--xlsx", str(folder / "scores.xlsx")])
            self.assertEqual(code, 0)
            self.assertIn("(tune half): 1 CVs", printed.getvalue())
            self.assertIn("1 WRONG, marked sure", printed.getvalue())
            self.assertTrue((folder / "scores.xlsx").exists())
            with self.assertRaises(SystemExit):
                self.run_main("score", folder / "drafts.json", "--xlsx", folder / "none.xlsx")

    def test_a_file_that_cannot_be_read_gives_exit_1(self):
        with tempfile.TemporaryDirectory() as folder:
            bad = Path(folder) / "cv.docx"
            bad.write_text("not a Word file", encoding="utf-8")
            self.assertEqual(self.run_main("read", bad, "--out", Path(folder) / "out"), 1)


class Service(unittest.TestCase):
    """reader/cv_service.py (D153): the reader over HTTP on 127.0.0.1, as BlueForce calls it."""

    ORIGIN = "http://localhost:5182"

    def setUp(self):
        import cv_service
        self.cv_service = cv_service
        self.folder = Path(tempfile.mkdtemp())
        self.root = self.folder / "files"
        (self.root / "w1").mkdir(parents=True)
        (self.root / "w1" / "cv.txt").write_text(CV, encoding="utf-8")
        (self.folder / "outside.txt").write_text(CV, encoding="utf-8")
        self.token = None
        self.start()

    def start(self, token=None):
        import threading
        self.reader = self.cv_service.Reader(self.folder / "data", [self.root])
        self.server = self.cv_service.serve(self.reader, 0, [self.ORIGIN], token, log=False)
        self.port = self.server.server_address[1]
        threading.Thread(target=self.server.serve_forever, daemon=True).start()

    def tearDown(self):
        self.server.shutdown()
        self.server.server_close()
        import shutil
        shutil.rmtree(self.folder, ignore_errors=True)

    def call(self, method, path, body=None, headers=None, raw=None):
        """(status, the JSON answer, the answer's headers)."""
        import http.client
        connection = http.client.HTTPConnection("127.0.0.1", self.port, timeout=60)
        data = raw if raw is not None else None if body is None else json.dumps(body).encode()
        sent = {"Content-Type": "application/json"} if data is not None else {}
        connection.request(method, path, body=data, headers={**sent, **(headers or {})})
        answer = connection.getresponse()
        text = answer.read()
        connection.close()
        return answer.status, (json.loads(text) if text else None), dict(answer.getheaders())

    def test_health(self):
        status, answer, _ = self.call("GET", "/health")
        self.assertEqual(status, 200)
        self.assertEqual((answer["ok"], answer["api"], answer["engine"]), (True, 1, "KRONOS CV reader"))

    def test_read_a_file_by_path_gives_blueforce_s_shape(self):
        status, answer, _ = self.call("POST", "/read", {"worker": "w1", "files": [{"path": "w1/cv.txt"}]})
        self.assertEqual(status, 200, answer)
        self.assertEqual(answer["worker"], "w1")
        self.assertEqual(answer["mobile"], "9000012345")
        self.assertEqual(answer["files"], ["cv.txt"])
        extraction = answer["extraction"]
        self.assertEqual(extraction["engine"], "KRONOS CV reader")
        self.assertEqual(extraction["pagesRead"], 1)
        self.assertLessEqual(set(extraction["fields"].values()), {"high", "low", "missing"})
        self.assertEqual(extraction["fields"]["mobile"], "high")
        self.assertIn("ids.Aadhaar.last4", extraction["fields"])
        self.assertNotIn("unreadable", extraction)
        self.assertEqual({i["type"]: i["last4"] for i in answer["bfCv"]["ids"]}.get("Aadhaar"), "0123")
        self.assertNotIn("2345 6789 0123", json.dumps(answer))
        kept = "".join(p.read_text(encoding="utf-8") for p in (self.folder / "data" / "text").iterdir())
        self.assertIn("XXXX XXXX 0123", kept)
        self.assertNotIn("2345 6789 0123", kept)

    def test_a_sent_file_is_read_then_deleted(self):
        data = base64_of(CV)
        status, answer, _ = self.call("POST", "/read", {"files": [{"name": "Resume.TXT", "data": data, "kind": "cv"}]})
        self.assertEqual(status, 200, answer)
        self.assertEqual(answer["files"], ["Resume.TXT"])
        self.assertEqual(answer["mobile"], "9000012345")
        self.assertEqual(list((self.folder / "data" / "uploads").iterdir()), [])

    def test_only_files_under_a_root(self):
        for path in ("../outside.txt", str(self.folder / "outside.txt")):
            status, answer, _ = self.call("POST", "/read", {"files": [{"path": path}]})
            self.assertEqual(status, 403, answer)
        status, _, _ = self.call("POST", "/read", {"files": [{"path": "w1/none.txt"}]})
        self.assertEqual(status, 404)
        status, _, _ = self.call("POST", "/read", {"files": [{"name": "run.exe", "data": base64_of("x")}]})
        self.assertEqual(status, 415)
        self.assertEqual(list((self.folder / "data" / "uploads").iterdir()), [])

    def test_bad_requests(self):
        self.assertEqual(self.call("POST", "/read", {"files": []})[0], 400)
        self.assertEqual(self.call("POST", "/read", {"worker": "../w1", "files": [{"path": "w1/cv.txt"}]})[0], 400)
        self.assertEqual(self.call("POST", "/read", {"files": [{"path": "w1/cv.txt", "kind": "photo"}]})[0], 400)
        self.assertEqual(self.call("POST", "/read", raw=b"not json")[0], 400)
        plain = self.call("POST", "/read", raw=b"{}", headers={"Content-Type": "text/plain"})
        self.assertEqual(plain[0], 415)
        self.assertEqual(self.call("GET", "/read")[0], 404)
        self.assertEqual(self.call("POST", "/nothing", {})[0], 404)

    def test_only_this_pc_and_allowed_pages(self):
        self.assertEqual(self.call("GET", "/health", headers={"Host": "reader.example.invalid"})[0], 400)
        status, _, _ = self.call("POST", "/read", {"files": [{"path": "w1/cv.txt"}]},
                                 headers={"Origin": "http://elsewhere.invalid"})
        self.assertEqual(status, 403)
        status, _, headers = self.call("OPTIONS", "/read", headers={"Origin": self.ORIGIN,
                                                                     "Access-Control-Request-Method": "POST"})
        self.assertEqual(status, 204)
        self.assertEqual(headers["Access-Control-Allow-Origin"], self.ORIGIN)
        self.assertEqual(self.call("OPTIONS", "/read", headers={"Origin": "http://elsewhere.invalid"})[0], 403)
        status, _, headers = self.call("GET", "/health", headers={"Origin": self.ORIGIN})
        self.assertEqual((status, headers["Access-Control-Allow-Origin"]), (200, self.ORIGIN))

    def test_a_token_when_one_is_set(self):
        self.server.shutdown()
        self.server.server_close()
        self.start(token="an-invented-token-0123456789")
        self.assertEqual(self.call("GET", "/health")[0], 401)
        self.assertEqual(self.call("GET", "/health", headers={"X-Reader-Token": "wrong"})[0], 401)
        self.assertEqual(self.call("GET", "/health", headers={"X-Reader-Token": "an-invented-token-0123456789"})[0], 200)

    def test_checked_answers_are_kept_masked_for_scoring(self):
        result = cv_fields.extract(pages(CV))
        saved = json.loads(json.dumps(result["bfCv"]))
        saved["personal"]["firstName"] = "Sample 2345 6789 0124"   # a number typed where it never belongs
        body = {"worker": "w1", "saved": saved, "mobile": "+91 90000 12345", "checked": {"mobile": {
            "by": "BF OBS", "at": "2026-12-08T10:00:00Z", "changed": False}}, "ignored": "x"}
        status, answer, _ = self.call("POST", "/checked", body)
        self.assertEqual((status, answer), (200, {"kept": "w1.json"}))
        record = json.loads((self.folder / "data" / "checked" / "w1.json").read_text(encoding="utf-8"))
        self.assertEqual(record["id"], "w1")
        self.assertNotIn("ignored", record)
        self.assertNotIn("2345 6789 0124", json.dumps(record))
        self.assertEqual(record["mobile"], "+91 90000 12345")
        draft = {"bfCv": result["bfCv"], "mobile": result["mobile"], "extraction": {"fields": result["fields"]}}
        rows = {r[1]: r[4] for r in cv_read.checked_rows({"w1": draft}, {"w1": record})}
        self.assertEqual(rows["mobile"], "right")
        self.assertEqual(self.call("POST", "/checked", {"worker": "w1"})[0], 400)
        self.assertEqual(self.call("POST", "/checked", {"worker": "a/b", "saved": {}})[0], 400)

    def test_it_never_keeps_data_inside_the_repo(self):
        with self.assertRaises(SystemExit):
            self.cv_service.Reader(ROOT / "reader" / "service-data")
        self.assertFalse((ROOT / "reader" / "service-data").exists())


def base64_of(text):
    import base64
    return base64.b64encode(text.encode("utf-8")).decode("ascii")


if __name__ == "__main__":
    unittest.main()
