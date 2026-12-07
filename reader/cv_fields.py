"""CV text to a draft of BlueForce's standard CV form, the BF CV (D148).

The draft has the shape of BlueForce's `domain/bfCv.ts`, and every field says how sure the reader is, as
`domain/aiExtraction.ts` does: "high", "low" (look at it) or "missing". Written rules only, no model. A value is
"high" when the CV labels it and the text was read well; anything guessed is "low". When in doubt it stays empty:
a person types it, which beats a wrong value they may not notice.
"""
import datetime as dt
import re

HIGH, LOW, MISSING = "high", "low", "missing"
SURE_ENOUGH = 75   # the OCR confidence a labelled value needs to be "high"

MONTHS = {m: i + 1 for i, m in enumerate(
    ("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"))}
_MONTH = r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*"

STATES = ("Andhra Pradesh", "Arunachal Pradesh", "Assam", "Bihar", "Chhattisgarh", "Goa", "Gujarat", "Haryana",
          "Himachal Pradesh", "Jharkhand", "Karnataka", "Kerala", "Madhya Pradesh", "Maharashtra", "Manipur",
          "Meghalaya", "Mizoram", "Nagaland", "Odisha", "Punjab", "Rajasthan", "Sikkim", "Tamil Nadu", "Telangana",
          "Tripura", "Uttar Pradesh", "Uttarakhand", "West Bengal", "Delhi", "Jammu and Kashmir", "Puducherry")
STATE_ALIASES = {r"\bU\.\s?P\b\.?": "Uttar Pradesh", r"\bM\.\s?P\b\.?": "Madhya Pradesh", r"\bOrissa\b": "Odisha",
                 r"\bA\.\s?P\b\.?": "Andhra Pradesh", r"\bW\.\s?B\b\.?": "West Bengal"}
COUNTRIES = {"India": r"\bindia\b", "UAE": r"\b(uae|u\.a\.e|dubai|abu\s?dhabi|sharjah)\b",
             "Saudi Arabia": r"\b(saudi|ksa|jubail|riyadh|dammam|yanbu)\b", "Qatar": r"\b(qatar|doha)\b",
             "Oman": r"\b(oman|muscat|sohar)\b", "Kuwait": r"\bkuwait\b", "Bahrain": r"\bbahrain\b"}

TRADE_WORDS = (  # the longer names first
    ("Pipe Fabricator", r"pipe\s*fabricator"), ("Fabricator", r"fabricator"), ("Pipe Fitter", r"pipe\s*fitter"),
    ("Assembly Fitter", r"assembly\s*fitter"), ("Fitter", r"fitter"), ("Welder", r"welder|welding"),
    ("Grinderman", r"grinder\s?man|\bgrinder\b"), ("Rigger", r"\brigger\b"), ("Helper", r"\bhelper\b"),
    ("Supervisor", r"\bsupervisor\b"), ("Foreman", r"\bforeman\b"), ("Electrician", r"\belectrician\b"),
    ("Turner", r"\bturner\b"), ("CNC Operator", r"cnc\s*operator"))
PROCESS_WORDS = (("GTAW", r"\b(gtaw|tig|argon)\b"), ("SMAW", r"\b(smaw|arc|stick)\b"),
                 ("GMAW", r"\b(gmaw|mig|mag|co2)\b"), ("FCAW", r"\b(fcaw|flux[\s-]?core[d]?)\b"))
_AFTER_MATERIAL = r"(?=\s*(?:pipe|plate|&|and\b|,|/|\+|weld|material|$))"
MATERIAL_WORDS = (
    ("Carbon steel", r"(?i:carbon\s*steel|mild\s*steel)|\bCS\b" + _AFTER_MATERIAL + r"|\bM\.?S\b\.?" + _AFTER_MATERIAL),
    ("Low-alloy steel", r"(?i:alloy\s*steel|cr[\s-]?mo)|\bP-?(?:11|22|91)\b"),
    ("Stainless steel", r"(?i:stainless)|\bS\.?S\b\.?" + _AFTER_MATERIAL + r"|\bSS\s?3\d\d\b"))
COMPANY = re.compile(r"\b(ltd|limited|pvt|private|llc|l\.l\.c|company|corporation|corp|engineering|engineers|industries|"
                     r"industrial|fabricators|fabrications?|constructions?|contracting|contractors?|enterprises?|"
                     r"infratech|infra|projects|group|services|works|heavy|steels?|est)\b\.?", re.I)
PHONE_WORD = re.compile(r"\b(mob(ile)?|phone|ph|contact|cell|whats\s?app|tel|call)\b|मोबाइल", re.I)
LABEL_WORDS = (r"father|mother|husband|wife|date\s*of|d\.?o\.?b|mobile|phone|contact|e-?mail|gender|sex|marital|"
               r"nationality|religion|language|passport|aadha?ar|education|qualification|experience|objective|skill|"
               r"declaration|hobbies|permanent|present|address|post\s*applied|position|designation")
NOT_A_NAME = re.compile(r"\b(curriculum|vitae|resume|bio|data|objective|profile|address|mobile|email|welder|fitter|"
                        r"welding|fabricator|application|post|certificate|government|govt|india|dear|sir|subject|"
                        r"education|experience|company|limited|pvt|ltd|name|father|date|birth|male|female)\b", re.I)


class Draft:
    def __init__(self):
        self.fields = {}

    def note(self, path, confidence):
        self.fields[path] = confidence


def sure(page, labelled=True):
    return HIGH if labelled and page["confidence"] >= SURE_ENOUGH else LOW


def lines_of(pages):
    """[(line, page number)], blank lines left out, runs of spaces made one."""
    out = []
    for number, page in enumerate(pages):
        for line in page["text"].split("\n"):
            line = re.sub(r"[ \t ]+", " ", line).strip(" |\t")
            if line:
                out.append((line, number))
    return out


# ---- dates -----------------------------------------------------------------------------------------------------------

def parse_date(text, first_year=1950, last_year=None):
    """The first date in `text` as YYYY-MM-DD (day first, as in India), or None."""
    last_year = last_year or dt.date.today().year + 30
    patterns = (
        (r"(?<!\d)(\d{1,2})\s*[./\-]\s*(\d{1,2})\s*[./\-]\s*(\d{4}|\d{2})(?!\d)", lambda g: (g[2], g[1], g[0])),
        (r"(?<!\d)(\d{1,2})\s*(?:st|nd|rd|th)?[\s\-.,/]*(" + _MONTH + r")[\s\-.,/']*(\d{4}|\d{2})(?!\d)",
         lambda g: (g[2], g[1], g[0])),
        (r"\b(" + _MONTH + r")[\s\-.]*(\d{1,2})\s*(?:st|nd|rd|th)?\s*,\s*(\d{4})", lambda g: (g[2], g[0], g[1])),
    )
    for pattern, order in patterns:
        for m in re.finditer(pattern, text, re.I):
            year, month, day = order(m.groups())
            month = MONTHS.get(month[:3].lower()) if month[0].isalpha() else int(month)
            year = int(year)
            if year < 100:
                year += 2000 if year <= dt.date.today().year % 100 + 20 else 1900
            try:
                date = dt.date(year, month or 0, int(day))
            except ValueError:
                continue
            if first_year <= date.year <= last_year:
                return date.isoformat()
    return None


# ---- the fields ------------------------------------------------------------------------------------------------------

def clean_name(value):
    value = re.split(r"(?i)\b(?:" + LABEL_WORDS + r")\b|\d|[|(]", value)[0]
    value = re.sub(r"(?i)^\s*(?:mr|mrs|ms|miss|shri|smt)\b\.?\s*", "", value)
    value = re.sub(r"[^A-Za-z. ]", " ", value)
    words = [w for w in value.replace(".", " ").split() if w]
    if not 1 <= len(words) <= 5 or sum(len(w) for w in words) < 3 or NOT_A_NAME.search(" ".join(words)):
        return None
    return " ".join(w.capitalize() if w.isupper() or w.islower() else w for w in words)


def lines_naming(lines, name):
    """How many lines hold every word of `name`: a person's own name is usually written more than once."""
    wanted = set(name.lower().split())
    return sum(1 for line, _ in lines if wanted <= set(re.sub(r"[^a-z]+", " ", line.lower()).split()))


def find_name(lines, pages):
    """A labelled name beats an unlabelled one; among several, the one the file repeats most (a scanned CV often
    comes with certificates and ID cards, which name examiners and relatives too). On a scan, sure only when repeated."""
    label = re.compile(r"^\W{0,3}(?:(?:candidate|applicant|full|your)(?:['’]s)?\s+name|name\s+of\s+(?:the\s+)?"
                       r"(?:candidate|applicant)|name)\b(?!\s+of\b)\s*[:\-–—=|.]*\s*(.*)$", re.I)
    labelled, loose = [], []
    for i, (line, page) in enumerate(lines):
        m = label.match(line)
        if m:
            value = m.group(1) or (lines[i + 1][0] if i + 1 < len(lines) else "")
            name = clean_name(value.lstrip(" :-"))
            if name:
                labelled.append((name, page))
    # No label: a CV usually opens with the person's name, or ends with it in brackets under the signature.
    top = [entry for entry in lines if entry[1] == 0][:8]
    signed = [(m.group(1), page) for line, page in lines for m in [re.fullmatch(r"\(\s*([A-Za-z. ]{5,40})\s*\)", line)] if m]
    for line, page in top + signed:
        if re.fullmatch(r"[A-Za-z. ]{5,40}", line) and 2 <= len(line.split()) <= 4 and not NOT_A_NAME.search(line):
            name = clean_name(line)
            if name:
                loose.append((name, page))
    for found, is_labelled in ((labelled, True), (loose, False)):
        if found:
            name, page = max(found, key=lambda f: lines_naming(lines, f[0]))   # the first of equals
            # A scan also needs the name twice: one misread or someone else's "Name:" must not look certain.
            confirmed = pages[page]["source"] != "ocr" or lines_naming(lines, name) >= 2
            return name, sure(pages[page], is_labelled and confirmed)
    return None, MISSING


def find_birth(lines, pages):
    label = re.compile(r"date\s*of\s*birth|\bd\.?\s?o\.?\s?b\b\.?|birth\s*date|born\s*on|जन्म\s*(?:तिथि|तारीख)", re.I)
    last = dt.date.today().year - 15
    for i, (line, page) in enumerate(lines):
        m = label.search(line)
        if not m:
            continue
        # On the label's line, or one of the two below it (a table is often read column by column). OCR drops the
        # separators of a date; beside a birth label, three groups of digits are still a date.
        for step, text in enumerate([line[m.end():]] + [after for after, _ in lines[i + 1:i + 3]]):
            text = re.sub(r"(?<!\d)(\d{1,2})\s+(\d{1,2})\s+((?:19|20)\d\d)(?!\d)", r"\1/\2/\3", text)
            date = parse_date(text, 1950, last)
            if date:
                return date, sure(pages[page], step == 0 or not re.search(r"\d", line[m.end():]))
    return None, MISSING


def find_gender(lines, pages):
    for line, page in lines:
        m = re.search(r"\b(?:gender|sex)\b\s*[:\-–—/|.]*\s*(female|male)\b", line, re.I)
        if m:
            return m.group(1).capitalize(), sure(pages[page])
    for line, _ in lines:
        m = re.search(r"\b(FEMALE|MALE|Female|Male)\b", line)
        if m and len(line) < 40:
            return m.group(1).capitalize(), LOW
    return None, None


def find_mobile(lines, pages):
    number = re.compile(r"(?<!\d)(?:\+?\s?91[\s\-]?|0)?([6-9]\d{4}[\s\-]?\d{5})(?!\d)")
    found = None
    for line, page in lines:
        for m in number.finditer(line):
            digits = re.sub(r"\D", "", m.group(1))
            if PHONE_WORD.search(line):
                return digits, sure(pages[page])
            found = found or digits
    return (found, LOW) if found else (None, MISSING)


def address_block(lines):
    """The address as written (the permanent one when there are two), and the page it is on."""
    label = re.compile(r"^\W{0,3}(permanent|present|current|residential|postal|local)?\s*(?:/\s*\w+\s*)?address\b"
                       r"\s*[:\-–—.]*\s*(.*)$", re.I)
    stop = re.compile(r"^\W{0,3}(?:" + LABEL_WORDS + r"|name)\b", re.I)
    found = []
    for i, (line, page) in enumerate(lines):
        m = label.match(line)
        if not m:
            continue
        parts = [m.group(2)]
        for after, _ in lines[i + 1:i + 4]:
            if stop.match(after) or "@" in after or PHONE_WORD.search(after):
                break
            parts.append(after)
            if re.search(r"(?<!\d)[1-9]\d{2}\s?\d{3}(?!\d)", after):
                break
        block = ", ".join(p.strip(" ,:-") for p in parts if p.strip(" ,:-"))
        if block:
            found.append(((m.group(1) or "").lower(), block, page))
    found.sort(key=lambda f: f[0] != "permanent")
    return (found[0][1], found[0][2]) if found else (None, None)


def find_address(lines, pages, draft):
    address = {"locality": "", "district": "", "state": "", "pincode": ""}
    block, page = address_block(lines)
    if not block:
        draft.note("personal.permanentAddress.pincode", MISSING)
        return address
    confidence = sure(pages[page])
    pin = re.search(r"(?<!\d)([1-9]\d{2})\s?(\d{3})(?!\d)", block)
    if pin:
        address["pincode"] = pin.group(1) + pin.group(2)
    draft.note("personal.permanentAddress.pincode", confidence if pin else MISSING)
    states = [s for s in STATES if re.search(r"\b" + s + r"\b", block, re.I)]
    states += [full for pattern, full in STATE_ALIASES.items() if re.search(pattern, block)]
    if states:
        address["state"] = states[0]
        draft.note("personal.permanentAddress.state", confidence)
    place = r"\s*[.:\-–]+\s*([A-Za-z]+(?: [A-Za-z]+)?)"
    for key, pattern in (("district", r"\b(?:dist(?:t|rict)?|dis)\b"), ("postOffice", r"\b(?:p\.?\s?o|post)\b"),
                         ("locality", r"\b(?:vill(?:age)?|v\.?p\.?o)\b")):
        m = re.search(pattern + place, block, re.I)
        if m:
            address[key] = m.group(1).title()
            draft.note(f"personal.permanentAddress.{key}", LOW)
    address["line"] = block[:160]
    draft.note("personal.permanentAddress.line", LOW)
    return address


def find_ids(lines, pages, draft):
    ids = []
    text_of = [p["text"] for p in pages]

    def add(kind, last4, confidence, extra=None):
        ids.append({"type": kind, "last4": last4, **(extra or {})})
        draft.note(f"ids.{kind}.last4", confidence)

    for kind, mention, number in (
            ("Aadhaar", r"aadh?aa?r|\badhar\b|आधार|uidai|unique identification", r"XXXX XXXX (\d{4})"),
            ("PAN", r"\bpan\b|income\s*tax|permanent account", r"XXXXXX(\d{3}[A-Z])"),
            ("Passport", r"pass\s?port", r"XXXX(?!X| )(\d{4})")):
        hit = None
        for line, page in lines:   # the number on the line that names it
            m = re.search(number, line)
            if m and re.search(mention, line, re.I):
                hit = (m.group(1), sure(pages[page]), page)
                break
        if not hit:                # or on a page that names it
            for page, text in enumerate(text_of):
                m = re.search(number, text)
                if m and re.search(mention, text, re.I):
                    hit = (m.group(1), LOW, page)
                    break
        if not hit:
            continue
        extra = {}
        if kind == "Passport":
            text = text_of[hit[2]]
            for key, label in (("expiryDate", r"(?:date\s*of\s*expiry|expiry\s*date|valid\s*(?:up\s?to|till|until))"),
                               ("issueDate", r"(?:date\s*of\s*issue|issue\s*date)")):
                m = re.search(label + r"(.{0,40})", text, re.I)
                date = parse_date(m.group(1), 1980) if m else None
                if date:
                    extra[key] = date
                    draft.note(f"ids.Passport.{key}", LOW)
            m = re.search(r"\b(ECNR|ECR)\b", text)
            if m:
                extra["emigration"] = m.group(1)
                draft.note("ids.Passport.emigration", LOW)
        add(kind, hit[0], hit[1], extra)
    return ids


def find_trade(lines, pages):
    label = re.compile(r"(?:post|position)\s+applied(?:\s+for)?|applied\s+for|designation|\btrade\b|job\s+title|"
                       r"\bcategory\b", re.I)
    for line, page in lines:
        m = label.search(line)
        if m:
            rest = line[m.end():]
            for trade, pattern in TRADE_WORDS:
                if re.search(pattern, rest, re.I):
                    return trade, sure(pages[page])
    text = "\n".join(line for line, _ in lines)
    counts = {}
    for trade, pattern in TRADE_WORDS:
        n = len(re.findall(pattern, text, re.I))
        if n:
            counts[trade] = n
            text = re.sub(pattern, " ", text, flags=re.I)   # "pipe fitter" is not also a "fitter"
    if not counts:
        return None, MISSING
    return max(counts, key=lambda t: (counts[t], t == "Welder")), LOW


def find_skills(pages, trade, draft):
    text = "\n".join(p["text"] for p in pages)
    read_well = min((p["confidence"] for p in pages if p["text"].strip()), default=0) >= SURE_ENOUGH
    skills = {}

    def put(field, picked, other=None, confidence=None):
        if picked or other:
            skills[field] = {"picked": picked, **({"other": other} if other else {})}
            draft.note(f"skills.{field}", confidence or (HIGH if read_well else LOW))

    if trade in (None, "Welder"):
        put("processes", [code for code, word in PROCESS_WORDS if re.search(word, text, re.I)])
        positions = re.findall(r"(?<![\w.])([1-6])\s?G(R?)(?![\w])", text, re.I)
        put("positions", sorted({n + "G" for n, _ in positions}),
            "6GR" if any(n == "6" and r for n, r in positions) else None)
        put("platePipe", [name for name, word in (("Plate", r"\bplates?\b"), ("Pipe", r"\bpip(?:e|es|ing|eline)\b"))
                          if re.search(word, text, re.I)], confidence=LOW)
        if "processes" not in skills:
            draft.note("skills.processes", MISSING)
        if "positions" not in skills:
            draft.note("skills.positions", MISSING)
    put("materials", [name for name, word in MATERIAL_WORDS if re.search(word, text, re.M)], confidence=LOW)
    return skills


def find_jobs(lines, draft):
    date = (r"(?:\d{1,2}\s*[./\-]\s*\d{1,2}\s*[./\-]\s*\d{2,4}|" + _MONTH + r"[\s\-.,']*\d{2,4}|"
            r"\d{1,2}\s*[./\-]\s*(?:19|20)\d\d|(?:19|20)\d\d)")
    span = re.compile(r"(?:\bfrom\s+)?(" + date + r")\s*(?:\bto\b|\btill\b|\bup\s?to\b|-|–|—)\s*(" + date +
                      r"|present|till\s*(?:date|now)|now|current|continu\w*)", re.I)
    not_work = re.compile(r"birth|valid|expiry|issue|passport|batch|passing|passed|school|board|\biti\b|college", re.I)

    def day(text, end=False):
        full = parse_date(text, 1970)
        if full:
            return full
        m = re.search(r"(" + _MONTH + r")[\s\-.,']*(\d{4}|\d{2})", text, re.I)
        if m:
            year = int(m.group(2)) + (2000 if len(m.group(2)) == 2 else 0)
            return f"{year}-{MONTHS[m.group(1)[:3].lower()]:02d}-01"
        m = re.search(r"(\d{1,2})\s*[./\-]\s*((?:19|20)\d\d)", text)
        if m and 1 <= int(m.group(1)) <= 12:
            return f"{m.group(2)}-{int(m.group(1)):02d}-01"
        m = re.search(r"(19|20)\d\d", text)
        return f"{m.group(0)}-{'12' if end else '01'}-01" if m else None

    jobs = []
    for i, (line, page) in enumerate(lines):
        m = span.search(line)
        if not m or not_work.search(line):
            continue
        near = [line[:m.start()] + " " + line[m.end():]]
        near += [lines[j][0] for j in (i - 1, i - 2, i + 1) if 0 <= j < len(lines) and not span.search(lines[j][0])]
        company = next((c for c in near if COMPANY.search(c)), None)
        start = day(m.group(1))
        if not company or not start:
            continue
        company = re.sub(r"(?i)^\W*(?:company|employer|worked (?:in|at|with)|working (?:in|at|with)|organi[sz]ation)"
                         r"(?:\s+name)?\s*[:\-–]*\s*", "", company)
        company = re.sub(r"\s*\b(?:from|since|duration|period)\b.*$", "", company, flags=re.I).strip(" ,:-–|()")[:80]
        around = " ".join([line] + near)
        job = {"company": company, "role": next((t for t, p in TRADE_WORDS if re.search(p, around, re.I)), ""),
               "city": "", "country": next((c for c, p in COUNTRIES.items() if re.search(p, around, re.I)), ""),
               "start": start, "serviceCertificate": False}
        if not re.match(r"(?i)present|till\s*(date|now)|now|current|continu", m.group(2)):
            job["end"] = day(m.group(2), end=True)
        if not company or any(j["company"] == company and j["start"] == start for j in jobs):
            continue
        n = len(jobs)
        for key in ("company", "role", "country", "start", "end"):
            if job.get(key):
                draft.note(f"experience.jobs.{n}.{key}", LOW)
        jobs.append(job)
        if len(jobs) == 10:
            break
    return jobs


def extract(pages):
    """{"bfCv", "mobile", "fields", "unreadable"} from [{"text", "source", "confidence"}]."""
    letters = sum(len(re.findall(r"\w", p["text"])) for p in pages)
    scanned = [p["confidence"] for p in pages if p["source"] == "ocr"]
    unreadable = letters < 150 or (len(scanned) == len(pages) and sum(scanned) / max(len(scanned), 1) < 35)
    draft = Draft()
    cv = {"candidateId": "", "personal": {"firstName": "", "lastName": "", "nationality": "Indian",
          "permanentAddress": {"locality": "", "district": "", "state": "", "pincode": ""}},
          "ids": [], "experience": {"none": False, "jobs": []}, "tradeTests": [], "skills": {}, "wpqs": [],
          "ibrs": [], "notInCv": []}
    if unreadable:
        return {"bfCv": cv, "mobile": "", "fields": {}, "unreadable": True}
    lines = lines_of(pages)
    personal = cv["personal"]

    name, confidence = find_name(lines, pages)
    if name:
        words = name.split()
        personal["firstName"] = " ".join(words[:-1]) if len(words) > 1 else words[0]
        personal["lastName"] = words[-1] if len(words) > 1 else ""
    draft.note("personal.firstName", confidence)
    draft.note("personal.lastName", confidence if personal["lastName"] else MISSING)
    born, confidence = find_birth(lines, pages)
    if born:
        personal["dateOfBirth"] = born
    draft.note("personal.dateOfBirth", confidence)
    gender, confidence = find_gender(lines, pages)
    if gender:
        personal["gender"] = gender
        draft.note("personal.gender", confidence)
    personal["permanentAddress"] = find_address(lines, pages, draft)
    cv["ids"] = find_ids(lines, pages, draft)
    trade, confidence = find_trade(lines, pages)
    if trade:
        cv["trade"] = trade
    draft.note("trade", confidence)
    mobile, confidence = find_mobile(lines, pages)
    draft.note("mobile", confidence)
    cv["skills"] = find_skills(pages, trade, draft)
    cv["experience"]["jobs"] = find_jobs(lines, draft)
    return {"bfCv": cv, "mobile": mobile or "", "fields": draft.fields, "unreadable": False}
