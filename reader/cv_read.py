"""The CV reader's command line (D148, docs/cv-reader-plan.md).

    python reader/cv_read.py read --manifest cvs.json --out DIR      {"<worker>": ["<file>", ...]} -> DIR/drafts.json
    python reader/cv_read.py read FILE_OR_FOLDER --out DIR           one draft per file
    python reader/cv_read.py score DIR/drafts.json --key answers.json --xlsx DIR/scores.xlsx

DIR must be outside this repo: drafts and text come from people's CVs and are never committed. The text of each file
(identity numbers already masked) is kept in DIR/text, so a change to the rules needs no second OCR run.
Exit code 1 when a file could not be read (the others are still done).
"""
import argparse
import datetime as dt
import hashlib
import json
import re
import sys
from collections import Counter
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import cv_fields  # noqa: E402
import cv_text  # noqa: E402

REPO = HERE.parent
ENGINE = "KRONOS CV reader"
CACHE_VERSION = 1   # raise it when cv_text reads or masks differently


def outside_repo(path):
    path = Path(path).resolve()
    if path == REPO or REPO in path.parents:
        sys.exit(f"{path} is inside the repo. CV text and drafts are personal data: choose a folder outside {REPO}.")
    return path


def cached_text(path, cache, exe, lang, max_pages):
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    kept = cache / f"{digest}.json"
    settings = [CACHE_VERSION, lang, max_pages]
    if kept.exists():
        data = json.loads(kept.read_text(encoding="utf-8"))
        if data.get("settings") == settings:
            return data
    data = {"settings": settings, **cv_text.read_file(path, exe, lang, max_pages)}
    kept.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return data


def read_one(files, cache, exe, lang, max_pages):
    """One draft from all of a worker's CV files, and the problems met."""
    pages, problems, count = [], [], 0
    for file in files:
        try:
            data = cached_text(Path(file), cache, exe, lang, max_pages)
        except (cv_text.ReadError, OSError) as error:
            problems.append(f"{Path(file).name}: {error}")
            continue
        pages += data["pages"]
        count += data["pageCount"]
    result = cv_fields.extract(pages) if pages else {"bfCv": None, "mobile": "", "fields": {}, "unreadable": True}
    extraction = {"at": dt.datetime.now().isoformat(timespec="seconds"), "engine": ENGINE, "pagesRead": len(pages),
                  "fields": result["fields"], **({"unreadable": True} if result["unreadable"] else {})}
    return {"bfCv": result["bfCv"], "mobile": result["mobile"], "extraction": extraction,
            "files": [Path(f).name for f in files], "pageCount": count, "problems": problems}


def manifest_of(args):
    if args.manifest:
        data = json.loads(Path(args.manifest).read_text(encoding="utf-8"))
        return {key: files for key, files in data.items() if files}
    if not args.source:
        sys.exit("Give a file, a folder or --manifest.")
    source = Path(args.source)
    if source.is_file():
        return {source.name: [str(source)]}
    return {p.relative_to(source).as_posix(): [str(p)] for p in sorted(source.rglob("*"))
            if p.is_file() and p.suffix.lower() in cv_text.SUPPORTED}


def read(args):
    out = outside_repo(args.out)
    cache = out / "text"
    cache.mkdir(parents=True, exist_ok=True)
    exe = cv_text.find_tesseract()
    lang = args.lang
    if exe:
        have = cv_text.tesseract_languages(exe)
        lang = "+".join(part for part in lang.split("+") if part in have) or "eng"
    else:
        print("Tesseract was not found: scans and photos can't be read.")
    manifest = manifest_of(args)
    drafts, failed = {}, 0
    for n, (key, files) in enumerate(manifest.items(), start=1):
        drafts[key] = read_one(files, cache, exe, lang, args.max_pages)
        failed += len(drafts[key]["problems"])
        print(f"{n}/{len(manifest)}: {drafts[key]['extraction']['pagesRead']} pages"
              + (", unreadable" if drafts[key]["extraction"].get("unreadable") else "")
              + (f", {len(drafts[key]['problems'])} problem(s)" if drafts[key]["problems"] else ""), flush=True)
    (out / "drafts.json").write_text(json.dumps(drafts, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"{len(drafts)} drafts in {out / 'drafts.json'}; {failed} file(s) could not be read")
    return 1 if failed else 0


# ---- scoring ---------------------------------------------------------------------------------------------------------

SCORED = ("name", "dateOfBirth", "mobile", "trade", "processes", "aadhaarLast4", "passportLast4")
RESULTS = ("right", "right, marked unsure", "wrong, marked unsure", "WRONG, marked sure", "missing")


def _words(name):
    return sorted(re.sub(r"[^a-z]+", " ", str(name).lower()).split())


def answer_of(draft, field):
    """(the value the draft gives, its confidence) for one scored field."""
    cv, fields = draft.get("bfCv") or {}, draft["extraction"]["fields"]
    personal = cv.get("personal", {})
    if field == "name":
        value = f"{personal.get('firstName', '')} {personal.get('lastName', '')}".strip()
        return value, fields.get("personal.firstName")
    if field == "dateOfBirth":
        return personal.get("dateOfBirth", ""), fields.get("personal.dateOfBirth")
    if field == "mobile":
        return draft.get("mobile", ""), fields.get("mobile")
    if field == "trade":
        return cv.get("trade", ""), fields.get("trade")
    if field == "processes":
        return cv.get("skills", {}).get("processes", {}).get("picked", []), fields.get("skills.processes")
    kind = "Aadhaar" if field == "aadhaarLast4" else "Passport"
    found = next((i["last4"] for i in cv.get("ids", []) if i["type"] == kind), "")
    return found, fields.get(f"ids.{kind}.last4")


def same(field, expected, got):
    if field == "name":
        return _words(expected) == _words(got)
    if field == "processes":
        return set(expected) == set(got)
    return str(expected) == str(got)


def judge(field, expected, draft):
    got, confidence = answer_of(draft, field)
    if not got:
        return "missing", got
    if same(field, expected, got):
        return ("right" if confidence == "high" else "right, marked unsure"), got
    return ("WRONG, marked sure" if confidence == "high" else "wrong, marked unsure"), got


def score_rows(drafts, key):
    """[(worker, field, expected, got, result)] for every known answer of every drafted worker."""
    rows = []
    for worker, answers in key.items():
        draft = drafts.get(worker)
        if not draft:
            continue
        for field in SCORED:
            if answers.get(field):
                result, got = judge(field, answers[field], draft)
                rows.append((worker, field, answers[field], got, result))
    return rows


def score(args):
    import openpyxl   # in requirements.txt
    xlsx = outside_repo(args.xlsx)
    drafts = json.loads(Path(args.drafts).read_text(encoding="utf-8"))
    key = json.loads(Path(args.key).read_text(encoding="utf-8"))
    rows = score_rows(drafts, key)
    book = openpyxl.Workbook()
    summary = book.active
    summary.title = "Summary"
    summary.append(["Field", "Answers known", *RESULTS])
    totals = Counter()
    for field in SCORED:
        counts = Counter(r[4] for r in rows if r[1] == field)
        totals.update(counts)
        summary.append([field, sum(counts.values()), *[counts[r] for r in RESULTS]])
    summary.append(["All", sum(totals.values()), *[totals[r] for r in RESULTS]])
    unreadable = sum(1 for w in key if drafts.get(w, {}).get("extraction", {}).get("unreadable"))
    summary.append([])
    summary.append(["CVs scored", sum(1 for w in key if w in drafts)])
    summary.append(["of them unreadable", unreadable])
    summary.column_dimensions["A"].width = 20
    for letter in "BCDEFG":
        summary.column_dimensions[letter].width = 22
    details = book.create_sheet("Details")
    details.append(["Worker", "Field", "Known answer", "Reader's answer", "Result"])
    for worker, field, expected, got, result in rows:
        details.append([worker, field, ", ".join(expected) if isinstance(expected, list) else expected,
                        ", ".join(got) if isinstance(got, list) else got, result])
    for letter, width in zip("ABCDE", (22, 16, 28, 28, 24)):
        details.column_dimensions[letter].width = width
    book.save(xlsx)
    for row in summary.iter_rows(min_row=1, max_row=len(SCORED) + 2, values_only=True):
        print(" | ".join(str(c) for c in row))
    print(f"CVs scored: {sum(1 for w in key if w in drafts)}, unreadable: {unreadable}; report in {xlsx}")
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(description="Read CVs into drafts of BlueForce's CV form, offline.")
    sub = parser.add_subparsers(dest="command", required=True)
    r = sub.add_parser("read")
    r.add_argument("source", nargs="?")
    r.add_argument("--manifest")
    r.add_argument("--out", required=True)
    r.add_argument("--lang", default="eng+hin")
    r.add_argument("--max-pages", type=int, default=cv_text.MAX_PAGES)
    s = sub.add_parser("score")
    s.add_argument("drafts")
    s.add_argument("--key", required=True)
    s.add_argument("--xlsx", required=True)
    args = parser.parse_args(argv)
    return read(args) if args.command == "read" else score(args)


if __name__ == "__main__":
    sys.exit(main())
