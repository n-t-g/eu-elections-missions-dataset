#!/usr/bin/env python3
"""Build data/reach, the Markdown version of data/raw, for use in RAG.

Runs entirely on this machine. PDFs are converted with Docling: a layout model finds headings,
paragraphs and reading order, TableFormer (accurate mode) rebuilds the tables, and the words
always come from the PDF's own text layer. OCR is never used.

    data/reach/<mission>/documents/<name>.md      text and tables, "<!-- page N -->" markers
    data/reach/<mission>/documents/<name>.json    DoclingDocument: every item with page and bbox
    data/reach/<mission>/*.md, recommendations/   the web pages saved by download_missions.py
    data/reach/conversion_report.csv              one line per PDF: quality, warnings, counts

Every .md starts with a YAML metadata block. Every PDF gets exactly one .md; when its text layer
is missing or unusable this is a warning, and the metadata says `needs_ocr: true`.

Re-running only converts what is missing (--force redoes everything).

Usage: .venv/bin/python scripts/convert_to_md.py [--check] [--only TEXT] [--workers N] [--force]
"""
import argparse
import collections
import concurrent.futures as cf
import csv
import json
import multiprocessing
import os
import re
import sys
import time
import unicodedata
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
os.environ.setdefault("HF_HOME", str(ROOT / ".cache" / "huggingface"))  # model files

import pymupdf

from download_missions import BASE, RAW, REFERENCES, Labels, write

REACH = ROOT / "data" / "reach"
REPORT_FIELDS = ["pdf", "text_quality", "needs_ocr", "language", "pages", "tables",
                 "text_captured", "pages_without_text", "pages_garbled", "unreadable_characters",
                 "warnings"]
MIN_CAPTURED = 0.9   # warn when less than this share of the PDF's words reaches the .md


# ---------------------------------------------------------------- text layer checks

SYMBOL_IN_WORD = re.compile(r'[A-Za-z0-9][\[\]{}|;@#^*+=~\\"&!$<>][A-Za-z0-9]')


def clean(text):
    """Tidy characters without guessing: \\x03 used as space, Arabic glyph forms, soft hyphens,
    dot leaders, and runs of the "unreadable" sign."""
    text = text.replace("\x03", " ").replace("\u00ad", "")
    text = text.replace("\u019f", "ti")  # how some Word versions encode the "ti" ligature
    text = re.sub(r"\.{5,}|(?:\. ){5,}", " ... ", text)
    text = re.sub(r"(?:\ufffd\s*){3,}", "\ufffd ", text)
    return re.sub(r"[\uFB00-\uFDFF\uFE70-\uFEFC]+",
                  lambda m: unicodedata.normalize("NFKC", m.group()), text)


def is_garbled(text):
    """True when characters exist but do not spell words (broken or legacy font encodings)."""
    chars = re.sub(r"\s", "", text)
    if len(chars) < 100:
        return False
    broken = sum(c == "\ufffd" or ord(c) < 32 or 0xE000 <= ord(c) <= 0xF8FF and
                 not 0xF000 <= ord(c) <= 0xF0FF  # Symbol/Wingdings bullets are harmless
                 for c in chars)
    if broken > 0.03 * len(chars):
        return True
    words = [w for w in text.split() if re.search(r"[A-Za-z]", w) and not re.search(r"@.*\.|://|www", w)]
    return len(words) >= 20 and sum(bool(SYMBOL_IN_WORD.search(w)) for w in words) > 0.1 * len(words)


def check_text_layer(path):
    """Look at every page: is there text, and does it spell words?"""
    pymupdf.TOOLS.mupdf_display_errors(False)
    without, garbled, texts, damaged = [], [], [], 0
    with pymupdf.open(path) as pdf:
        count = len(pdf)
        for number, page in enumerate(pdf, 1):
            text = clean(page.get_text())
            texts.append(text)
            chars = len(re.sub(r"\s", "", text))
            # Control characters or symbols where letters should be: a font with a broken encoding.
            damaged += len(re.findall(r"[\x01\x02\x04-\x08\x0e-\x1f\ufffd]"
                                      r"|(?<=[a-z])[&#{}~\\\u00a5\u00bf\u0372](?=[a-z])",
                                      re.sub(r"\S*(?:://|www\.|@)\S*", "", text)))
            if is_garbled(text):
                garbled.append(number)
            elif chars < 250:
                area = abs(page.rect) or 1
                image = max((abs(pymupdf.Rect(i["bbox"]) & page.rect) / area
                             for i in page.get_image_info()), default=0)
                drawn = len(page.get_drawings()) > 300  # letters drawn as shapes
                if image > 0.4 or drawn or (chars < 30 and count <= 2):
                    without.append(number)
    # A photo on the first or last page of a longer document is a cover, not missing text.
    covers = {1, count} if count > 3 else set()
    missing = [n for n in without if n not in covers]
    if len(missing) >= count - len(covers):
        quality = "none"
    elif len(garbled) > 0.5 * count:
        quality = "garbled"
    elif missing or garbled or damaged >= 3:
        quality = "partial"
    else:
        quality = "ok"
    return {"pages": count, "text_quality": quality, "needs_ocr": quality != "ok",
            "pages_without_text": missing, "pages_garbled": garbled,
            "damaged_letters": damaged}, texts


def detect_language(text):
    """ISO 639 code. Scripts first, then a statistical model for Latin and Cyrillic text."""
    letters = collections.Counter()
    for char in text[:200_000]:
        if char.isalpha():
            letters[unicodedata.name(char, "?").split()[0]] += 1
    if sum(letters.values()) < 50:
        return None
    script = letters.most_common(1)[0][0]
    by_script = {"THAANA": "dv", "MYANMAR": "my", "SINHALA": "si", "TAMIL": "ta", "KHMER": "km",
                 "BENGALI": "bn", "DEVANAGARI": "ne", "TIBETAN": "dz", "ETHIOPIC": "am"}
    if script in by_script:
        return by_script[script]
    if script == "ARABIC":
        urdu = sum(text.count(c) for c in "ٹڈڑںے")
        farsi = sum(text.count(c) for c in "پچژگ")
        return "ur" if urdu > 0.01 * len(text) else "fa" if farsi > 0.01 * len(text) else "ar"
    words = re.findall(r"[^\W\d_]+(?:['’][^\W\d_]+)?", text.lower())
    if sum(w in ("ne'ebé", "ne’ebé", "husi", "eleisaun", "iha") for w in words) > 0.015 * len(words):
        return "tet"
    import py3langid
    py3langid.set_languages(["en", "fr", "es", "pt", "sq", "sr", "hr", "id", "tl", "mg", "sw", "rw", "de"])
    code = py3langid.classify(text[:20_000])[0]
    return "sr" if code == "hr" else code


# ---------------------------------------------------------------- metadata

def front_matter(meta):
    """YAML header. JSON scalars and lists are valid YAML, which avoids any quoting trouble."""
    lines = [f"{k}: {json.dumps(v, ensure_ascii=False)}" for k, v in meta.items()
             if v is not None and v != [] and v != ""]
    return "---\n" + "\n".join(lines) + "\n---\n\n"


def load_missions():
    """folder name -> (metadata shared by every file of the mission, mission.json)"""
    def read(path):
        return json.loads(path.read_text(encoding="utf-8"))
    site = RAW / "_site"
    labels = Labels(read(site / "translations_en.json"),
                    {n: read(site / f"reference_{n}.json") for n in REFERENCES})
    listed = {m["id"]: m for m in read(site / "missions_list.json")}
    missions = {}
    for path in sorted(RAW.glob("*/mission.json")):
        m = read(path)
        row = listed[m["id"]]
        missions[path.parent.name] = ({
            "mission": m["title"], "mission_id": m["id"], "mission_type": m["type"],
            "country": labels("countries", m["countryId"]), "country_code": row["countryCode"],
            "region": labels("regions", row["regionId"]), "year": row["year"],
            "election_types": [labels("electionTypes", i) for i in m["electionTypeIds"] or []],
            "election_dates": [iso(d) for d in m["electionDates"] or []],
            "mission_start_date": iso(m["missionStartDate"]),
            "refers_to_missions": [r["title"] for r in m["referredMissions"] or []],
        }, m)
    return missions, labels


def iso(date):
    """The site writes dates as dd/mm/yyyy."""
    return "-".join(reversed(date.split("/"))) if date else None


def copy_pages(missions, labels):
    """The web pages are already Markdown in data/raw; add metadata and place them in data/reach."""
    count = 0
    for folder, (shared, mission) in missions.items():
        source = f"{BASE}missions/{mission['id']}"
        pages = [("mission.md", "Mission page", {}), ("mission_export.md", "Mission export", {})]
        for path in sorted((RAW / folder / "recommendations").glob("*.json")):
            rec = json.loads(path.read_text(encoding="utf-8"))
            pages.append((f"recommendations/{path.stem}.md", "Recommendation", {
                "recommendation_number": rec["recommendationNumber"],
                "recommendation_id": rec["id"],
                "priority": bool(rec["priorityLevel"]),
                "area_of_assessment": labels("assessmentAreas", rec["assessmentAreaId"]),
                "international_standards": [
                    labels("internationalStandards", s["internationalStandardId"])
                    for s in rec["keyInternationalStandards"] or []],
                "source_url": f"{source}/recommendations/{rec['id']}"}))
        for name, kind, extra in pages:
            meta = {**shared, "document_type": kind, "language": "en", "source_url": source, **extra}
            body = (RAW / folder / name).read_text(encoding="utf-8")
            write(REACH / folder / name, front_matter(meta) + body)
            count += 1
    for path in sorted((RAW / "_site").glob("*.md")):
        meta = {"document_type": "Site page", "language": "en", "source_url": BASE + "home"}
        write(REACH / "_site" / path.name, front_matter(meta) + path.read_text(encoding="utf-8"))
        count += 1
    return count


def pdf_jobs(missions):
    """(pdf path relative to data/raw, metadata) for every PDF."""
    manifest = json.loads((RAW / "manifest.json").read_text(encoding="utf-8"))
    for d in manifest["documents"]:
        yield f"{d['folder']}/{d['file']}", {
            **missions[d["folder"]][0], "document_type": d["type_label"],
            "issue_date": iso(d["issue_date"]), "title": Path(d["published_name"]).stem,
            "source_file": f"{d['folder']}/{d['file']}", "source_url": d["url"],
            "sha256": d["sha256"]}
    yield "_site/userguide.pdf", {"title": "MRR user guide", "document_type": "User guide",
                                  "source_file": "_site/userguide.pdf",
                                  "source_url": BASE + "help/userguide.pdf"}


# ---------------------------------------------------------------- PDF conversion (worker side)

_converter = None


def start_worker(threads, device):
    global _converter
    import logging
    import warnings
    warnings.filterwarnings("ignore")
    logging.disable(logging.WARNING)
    from docling.datamodel.accelerator_options import AcceleratorOptions
    from docling.datamodel.base_models import InputFormat
    from docling.datamodel.pipeline_options import (PdfPipelineOptions, TableFormerMode,
                                                    TableStructureOptions)
    from docling.document_converter import DocumentConverter, PdfFormatOption
    options = PdfPipelineOptions(
        do_ocr=False,
        table_structure_options=TableStructureOptions(mode=TableFormerMode.ACCURATE),
        accelerator_options=AcceleratorOptions(num_threads=threads, device=device))
    options.heading_hierarchy_options.enabled = True  # real heading levels, not all "##"
    _converter = DocumentConverter(
        format_options={InputFormat.PDF: PdfFormatOption(pipeline_options=options)})


def to_markdown(document):
    from docling_core.transforms.serializer.base import SerializationResult
    from docling_core.transforms.serializer.common import create_ser_result
    from docling_core.transforms.serializer.markdown import (MarkdownDocSerializer,
                                                             MarkdownParams)

    class PageNumberSerializer(MarkdownDocSerializer):
        def serialize_doc(self, *, parts, **kwargs) -> SerializationResult:
            text = "\n\n".join(p.text for p in parts if p.text)
            for mark, _, page in list(self._get_page_breaks(text=text)):
                text = text.replace(mark, f"<!-- page {page} -->")
            return create_ser_result(text=text, span_source=parts)

    params = MarkdownParams(page_break_placeholder="", image_placeholder="", compact_tables=True,
                            escape_html=False, escape_underscores=False, traverse_pictures=True)
    body = PageNumberSerializer(doc=document, params=params).serialize().text
    first = min((p.page_no for item, _ in document.iterate_items(traverse_pictures=True)
                 for p in item.prov[:1]), default=1)
    return f"<!-- page {first} -->\n\n{body.strip()}\n"


def bag(text):
    return collections.Counter(re.findall(r"\w+", unicodedata.normalize("NFKC", text).lower()))


def convert(job):
    """Convert one PDF. Returns its line for the report."""
    name, meta = job
    pdf, target = RAW / name, (REACH / name).with_suffix(".md")
    check, texts = check_text_layer(pdf)
    row = {"pdf": name, **check, "language": None, "tables": 0, "text_captured": None,
           "warnings": []}
    if check["needs_ocr"]:
        row["warnings"].append(f"needs OCR (text layer: {check['text_quality']})")
    if check["text_quality"] != "garbled":
        row["language"] = detect_language(" ".join(texts))

    result = _converter.convert(pdf, raises_on_error=False)
    if result.status.name not in ("SUCCESS", "PARTIAL_SUCCESS"):
        raise RuntimeError("; ".join(e.error_message for e in result.errors) or result.status.name)
    if result.errors or result.status.name != "SUCCESS":
        row["warnings"].append("partly converted: "
                               + "; ".join(e.error_message for e in result.errors)[:300])
    document = result.document
    for item in document.texts:
        item.text = clean(item.text)
    for item in document.tables:
        for cell in item.data.table_cells:
            cell.text = clean(cell.text)
    body = to_markdown(document)
    row["unreadable_characters"] = len(re.findall(r"[\ufffd\x01-\x08\x0e-\x1f\ue000-\uf8ff]", body))
    if row["unreadable_characters"]:
        row["warnings"].append(f"{row['unreadable_characters']} places with unreadable characters")
    if row["unreadable_characters"] >= 3 and row["text_quality"] == "ok":
        row.update(text_quality="partial", needs_ocr=True)

    # Completeness: which share of the PDF's own words (running headers/footers aside) is in the .md?
    furniture = bag(" ".join(t.text for t in document.texts if t.content_layer.value == "furniture"))
    words = bag(" ".join(texts)) - furniture
    if sum(words.values()) >= 50:
        row["text_captured"] = round(sum((words & bag(body)).values()) / sum(words.values()), 3)
        if row["text_captured"] < MIN_CAPTURED and check["text_quality"] != "garbled":
            row["warnings"].append(f"only {row['text_captured']:.0%} of the text was captured")
    row["tables"] = len(document.tables)

    quality = {k: row[k] for k in ("language", "pages", "tables", "text_quality", "needs_ocr",
                                   "pages_without_text", "pages_garbled",
                                   "unreadable_characters", "text_captured")}
    write(target.with_suffix(".json"),
          json.dumps(document.export_to_dict(), ensure_ascii=False, separators=(",", ":")))
    write(target, front_matter({**meta, **quality, "converter": "docling, no OCR"}) + body)
    return row


# ---------------------------------------------------------------- main

def check_only(job):
    check, texts = check_text_layer(RAW / job[0])
    return {"pdf": job[0], **check}


def read_report():
    path = REACH / "conversion_report.csv"
    if not path.exists():
        return {}
    with path.open(encoding="utf-8", newline="") as f:
        return {row["pdf"]: row for row in csv.DictReader(f)}


def write_report(rows):
    path = REACH / "conversion_report.csv"
    with path.with_suffix(".part").open("w", encoding="utf-8", newline="") as f:
        out = csv.DictWriter(f, REPORT_FIELDS, extrasaction="ignore")
        out.writeheader()
        for _, row in sorted(rows.items()):
            out.writerow({k: "; ".join(map(str, v)) if isinstance(v, list) else v
                          for k, v in row.items()})
    path.with_suffix(".part").replace(path)


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--check", action="store_true",
                        help="only list the PDFs whose text layer is missing or unusable")
    parser.add_argument("--only", help="only PDFs whose path contains this text")
    parser.add_argument("--force", action="store_true", help="convert again what already exists")
    parser.add_argument("--workers", type=int, default=4, help="PDFs converted in parallel")
    parser.add_argument("--threads", type=int, default=5, help="CPU threads per worker")
    parser.add_argument("--device", default="cpu", choices=["cpu", "cuda", "auto"])
    args = parser.parse_args()

    missions, labels = load_missions()
    jobs = [j for j in pdf_jobs(missions) if not args.only or args.only in j[0]]
    spawn = multiprocessing.get_context("spawn")

    if args.check:
        with cf.ProcessPoolExecutor(args.workers * args.threads, mp_context=spawn) as pool:
            rows = [r for r in pool.map(check_only, jobs, chunksize=8) if r["needs_ocr"]]
        affected = 0
        for quality, meaning in [("none", "no text at all"), ("garbled", "text is unreadable"),
                                 ("partial", "some pages are affected")]:
            found = [r for r in rows if r["text_quality"] == quality]
            print(f"\n{quality.upper()} - {meaning}: {len(found)} PDFs")
            for r in found:
                pages = sorted(r["pages_without_text"] + r["pages_garbled"])
                affected += r["pages"] if quality != "partial" else len(pages)
                print(f"  {r['pdf']}  ({r['pages']} pages"
                      + (f", affected: {pages}" if quality == "partial" else "")
                      + (f", {r['damaged_letters']} unreadable letters" if r["damaged_letters"] else "") + ")")
        print(f"\n{len(rows)} of {len(jobs)} PDFs need OCR, about {affected} pages in them")
        return 0

    print(f"{copy_pages(missions, labels)} web pages written with metadata")
    report = read_report()
    todo = [j for j in jobs if args.force or j[0] not in report
            or not (REACH / j[0]).with_suffix(".md").exists()]
    print(f"{len(jobs)} PDFs, {len(jobs) - len(todo)} already converted, {len(todo)} to do")
    os.environ["OMP_NUM_THREADS"] = str(args.threads)
    failed, warned, pages, start = [], 0, 0, time.time()
    with cf.ProcessPoolExecutor(args.workers, mp_context=spawn, initializer=start_worker,
                                initargs=(args.threads, args.device)) as pool:
        futures = {pool.submit(convert, j): j[0] for j in todo}
        for done, future in enumerate(cf.as_completed(futures), 1):
            name = futures[future]
            try:
                row = future.result()
            except Exception as exc:
                failed.append(name)
                print(f"[{done}/{len(todo)}] FAILED {name}: {type(exc).__name__}: {exc}", flush=True)
                continue
            report[name] = row
            pages += row["pages"]
            warned += bool(row["warnings"])
            note = f"  WARNING: {'; '.join(row['warnings'])}" if row["warnings"] else ""
            print(f"[{done}/{len(todo)}] {name} ({row['pages']} pages, {row['tables']} tables, "
                  f"{pages / (time.time() - start):.1f} pages/s overall){note}", flush=True)
            if done % 20 == 0:
                write_report(report)
    write_report(report)
    print(f"\n{len(todo) - len(failed)} converted, {warned} with warnings, {len(failed)} failed. "
          f"Details: {(REACH / 'conversion_report.csv').relative_to(ROOT)}")
    for name in failed:
        print("  FAILED", name)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
