#!/usr/bin/env python3
"""Mirror the EU Election Missions repository into data/raw.

The website is a single-page app on top of a public JSON API. This script walks that API
(only following links the API itself advertises) and writes, for every mission:

    data/raw/<year>-<country>-<electionType>/
        mission.json / mission.md              the mission information page
        mission_export.xlsx / .md              the page's "Export" Excel sheet
        recommendations.json                   the recommendation list, as returned
        recommendations/NN.json / NN.md        each recommendation page
        recommendations/NN_export.xlsx         each recommendation's "Export" Excel sheet
        documents/*.pdf                        every published document

Content that belongs to the site rather than to one mission goes to data/raw/_site, and
data/raw/manifest.json lists every document with its source URL, type, date and checksum.

Re-running is safe: documents already on disk with the right size are not fetched again.
Anything missing or inconsistent is listed at the end and the exit code is 1.

Usage: .venv/bin/python scripts/download_missions.py [--limit N] [--workers N]
"""
import argparse
import collections
import concurrent.futures as cf
import datetime
import hashlib
import html
import json
import re
import sys
import threading
import time
import unicodedata
from pathlib import Path

import openpyxl
import requests

BASE = ("https://ec.europa.eu/info/strategy/relations-non-eu-countries/types-relations-and-"
        "partnerships/election-observation/mission-recommendations-repository/")
RAW = Path(__file__).resolve().parent.parent / "data" / "raw"
REFERENCES = ["countries", "regions", "missionTypes", "electionTypes", "assessmentAreas",
              "internationalStandards", "changeInLegalFrameworks", "organisations",
              "implementationStatuses", "constraintLevels", "publicSearchMissionTypes"]

# Every field the .md writers below know about. An unknown field is reported as a problem, so
# that a change in the API can never silently drop information from the .md files.
KNOWN = {
    "mission": {"id", "version", "type", "countryId", "electionDates", "electionTypeIds",
                "missionDocuments", "referredMissions", "missionStartDate", "title", "_links"},
    "document": {"id", "version", "name", "sizeInBytes", "uuid", "type", "issueDate", "label"},
    "recommendation": {"id", "version", "recommendationNumber", "description",
                       "contextDescription", "assessmentAreaId", "keyInternationalStandards",
                       "changeInLegalFrameworkId", "changeInLegalFrameworkAdditionalInfo",
                       "targetStakeholders", "priorityLevel", "implementationStatusId", "_links"},
    "standard": {"id", "version", "internationalStandardId", "references"},
    "reference": {"id", "version", "organisationId", "article", "document", "text",
                  "constraintLevel"},
}

problems: list[str] = []
_local = threading.local()


def problem(message):
    problems.append(message)
    print(f"  PROBLEM: {message}", flush=True)


# ---------------------------------------------------------------- HTTP

def request(path, expect, payload=None, accept="*/*", tries=6):
    """GET (or POST, with a payload) and return the body, retrying transient failures.

    `expect` is checked against the body because unknown paths answer 200 with the app's HTML.
    """
    session = getattr(_local, "session", None)
    if session is None:
        session = _local.session = requests.Session()
    error = None
    for attempt in range(tries):
        if attempt:
            time.sleep(min(2 ** attempt, 30))
        try:
            response = session.request("GET" if payload is None else "POST", BASE + path,
                                       json=payload, headers={"Accept": accept},
                                       timeout=(15, 180))
        except requests.RequestException as exc:
            error = exc
            continue
        if response.status_code == 200 and expect(response.content):
            return response.content
        error = f"HTTP {response.status_code}, {len(response.content)} bytes"
        if response.status_code in (400, 401, 403, 404, 422):
            break
    raise RuntimeError(f"{path}: {error}")


def is_json(body):
    return body.lstrip()[:1] in (b"{", b"[")


def is_xlsx(body):
    return body[:4] == b"PK\x03\x04"


def is_pdf(body):
    return b"%PDF-" in body[:1024]


def get_json(path, payload=None):
    return json.loads(request(path, is_json, payload, accept="application/json"))


def get_pages(path, payload):
    """All rows of a paged endpoint. The server caps the page size at 50."""
    rows, page = [], 0
    while True:
        data = get_json(f"{path}?page={page}&size=50&sort=-year,country", payload)
        rows += data["content"]
        page += 1
        if len(rows) >= data["total"] or not data["content"]:
            break
    if len({r["id"] for r in rows}) != data["total"]:
        problem(f"{path}: {data['total']} announced, {len({r['id'] for r in rows})} received")
    return rows


# ---------------------------------------------------------------- files and text

def write(path, content):
    path.parent.mkdir(parents=True, exist_ok=True)
    if isinstance(content, str):
        content = content.encode("utf-8")
    partial = path.with_name(path.name + ".part")
    partial.write_bytes(content)
    partial.replace(path)


def write_json(path, data):
    write(path, json.dumps(data, ensure_ascii=False, indent=2) + "\n")


def slug(text):
    """'Kosovo (under UNSCR 1244/99)' -> 'kosovo', 'São Tomé and Príncipe' -> 'sao-tome-...'"""
    text = re.sub(r"\(.*?\)", "", text)
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "-", text).strip("-")


def cell(value):
    """A value as the content of one Markdown table cell."""
    text = "" if value is None else str(value).strip()
    return re.sub(r"\s*\n\s*", "<br>", text).replace("|", "\\|")


def table(header, rows):
    lines = ["| " + " | ".join(header) + " |", "|" + " --- |" * len(header)]
    lines += ["| " + " | ".join(cell(v) for v in row) + " |" for row in rows]
    return "\n".join(lines)


def link(text, target):
    return f"[{cell(text)}](<{target}>)"


def xlsx_to_md(path, title):
    """Every non-empty sheet of a workbook as a Markdown table."""
    parts = [f"# {title}"]
    for sheet in openpyxl.load_workbook(path):
        rows = [["" if v is None else (int(v) if isinstance(v, float) and v.is_integer() else v)
                 for v in row] for row in sheet.iter_rows(values_only=True)]
        rows = [r for r in rows if any(str(v).strip() for v in r)]
        if not rows:
            continue
        used = [i for i in range(len(rows[0])) if any(str(r[i]).strip() for r in rows)]
        rows = [[r[i] for i in used] for r in rows]
        parts += [f"## {sheet.title}", table([cell(v) for v in rows[0]], rows[1:])]
    return "\n\n".join(parts) + "\n"


def check_fields(kind, data, where):
    unknown = set(data) - KNOWN[kind]
    if unknown:
        problem(f"{where}: {kind} has fields this script does not write to .md: {sorted(unknown)}")


# ---------------------------------------------------------------- labels

class Labels:
    """Turns the API's numeric ids into the labels shown on the website."""

    def __init__(self, translations, references):
        self.tr = translations
        self.ref = {name: {r["id"]: r for r in rows} for name, rows in references.items()}

    def __call__(self, name, ident):
        if ident is None:
            return ""
        row = self.ref[name].get(ident)
        if row is None:
            problem(f"unknown {name} id {ident}")
            return str(ident)
        return self.text(row["labelKey"])

    def text(self, key):
        return self.tr.get(key, key).strip()


def folder_names(missions, labels):
    """year-country-electionType for each mission id.

    Follow-up missions have no election type on the site, so their mission type (efm) is used.
    If two missions still share a name, the ones that are not EOMs get their type appended.
    """
    def base(m):
        types = [labels("electionTypes", i) for i in m["electionTypeIds"] or []] or [m["type"]]
        return "-".join([str(m["year"]), slug(labels("countries", m["countryId"]))]
                        + [slug(t) for t in types])
    names = {m["id"]: base(m) for m in missions}
    counts = collections.Counter(names.values())
    for m in missions:
        if counts[names[m["id"]]] > 1 and m["type"] != "EOM":
            names[m["id"]] += "-" + slug(m["type"])
    clashes = [n for n, c in collections.Counter(names.values()).items() if c > 1]
    if clashes:
        sys.exit(f"Folder names are not unique: {clashes}")
    return names


def file_names(documents):
    """A unique, safe file name per document uuid, keeping the published name if possible."""
    def safe(name):
        name = re.sub(r'[\x00-\x1f/\\:*?"<>|]+', "_", name).strip()
        stem, dot, ext = name.rpartition(".")
        return f"{stem.strip()}.{ext.strip()}" if dot else name
    names = {d["uuid"]: safe(d["name"]) for d in documents}
    counts = collections.Counter(n.lower() for n in names.values())
    for uuid, name in names.items():
        if counts[name.lower()] > 1:
            stem, _, ext = name.rpartition(".")
            names[uuid] = f"{stem}__{uuid[:8]}.{ext}"
    return names


# ---------------------------------------------------------------- markdown pages

def mission_md(mission, listed, names, recommendations, folders, labels):
    info = [("Mission", mission["title"]),
            ("Country", labels("countries", mission["countryId"])),
            ("Region", labels("regions", listed["regionId"])),
            ("Year", listed["year"]),
            ("Mission Type", labels("missionTypes", mission["type"])),
            ("Mission Start Date", mission["missionStartDate"]),
            ("Election Date(s)", ", ".join(mission["electionDates"] or [])),
            ("Election Type(s)", ", ".join(labels("electionTypes", i)
                                           for i in mission["electionTypeIds"] or []))]
    rows = [(k, v) for k, v in info if v]
    md = [f"# {mission['title']}", f"Source: {BASE}missions/{mission['id']}",
          "## General Information"]
    text = table(["Field", "Value"], rows)
    for ref in mission["referredMissions"] or []:
        target = folders.get(ref["id"])
        shown = link(ref["title"], f"../{target}/mission.md") if target else cell(ref["title"])
        text += f"\n| Refers to Mission | {shown} |"
    md += [text, "## Documents"]
    lines = ["| Document | Type | Issue Date |", "| --- | --- | --- |"]
    for d in mission["missionDocuments"] or []:
        lines.append(f"| {link(d['name'], 'documents/' + names[d['uuid']])} "
                     f"| {cell(labels.text(d['label']))} | {cell(d['issueDate'])} |")
    md += ["\n".join(lines), "## Recommendations"]
    if recommendations is None:
        md.append("The site does not publish a recommendations section for this mission.")
    elif not recommendations:
        md.append(labels.text("recommendation.empty.list"))
    else:
        lines = ["| Number | Area of Assessment | International Commitment(s)/Standard(s) "
                 "| Targeted Stakeholder(s) |", "| --- | --- | --- | --- |"]
        for r, stem in recommendations:
            standards = [labels("internationalStandards", i)
                         for i in r["keyInternationalStandardsIds"] or []]
            lines.append(f"| {link(r['recommendationNumber'], f'recommendations/{stem}.md')} "
                         f"| {cell(labels('assessmentAreas', r['assessmentAreaId']))} "
                         f"| {cell('; '.join(standards))} "
                         f"| {cell('; '.join(s.strip() for s in r['targetStakeholders'] or []))} |")
        md += [f"Total Number: {len(recommendations)}", "\n".join(lines)]
    return "\n\n".join(md) + "\n"


def recommendation_md(rec, mission, labels):
    md = [f"# Recommendation {rec['recommendationNumber']}",
          f"Mission: [{mission['title']}](../mission.md)",
          f"Source: {BASE}missions/{mission['id']}/recommendations/{rec['id']}"]
    facts = [f"- **Recommendation Number:** {rec['recommendationNumber']}",
             f"- **Noted as Priority:** {'Yes' if rec.get('priorityLevel') else 'No'}",
             f"- **Area of Assessment:** {labels('assessmentAreas', rec['assessmentAreaId'])}"]
    if rec.get("implementationStatusId") is not None:
        facts.append("- **Implementation Status:** "
                     + labels("implementationStatuses", rec["implementationStatusId"]))
    md += ["\n".join(facts), "## Text of the Recommendation", (rec["description"] or "").strip()]
    if rec.get("contextDescription"):
        md += ["## Context (and reference to the relevant section of the Final Report)",
               rec["contextDescription"].strip()]
    if rec.get("keyInternationalStandards"):
        md.append("## Key Relevant International Commitment(s)/Standard(s) or National Legislation")
        for standard in rec["keyInternationalStandards"]:
            check_fields("standard", standard, mission["title"])
            md.append("### " + labels("internationalStandards",
                                      standard["internationalStandardId"]))
            rows = []
            for ref in standard["references"] or []:
                check_fields("reference", ref, mission["title"])
                rows.append([labels("organisations", ref["organisationId"]), ref["document"],
                             ref["article"], ref["text"],
                             labels("constraintLevels", ref["constraintLevel"])])
            if rows:
                md.append(table(["Organisation", "Document", "Article(s)", "Text",
                                 "Level of Constraint"], rows))
    if rec.get("changeInLegalFrameworkId") is not None or \
            rec.get("changeInLegalFrameworkAdditionalInfo"):
        md += ["## Change in Legal Framework",
               f"**Level:** {labels('changeInLegalFrameworks', rec.get('changeInLegalFrameworkId'))}"]
        if rec.get("changeInLegalFrameworkAdditionalInfo"):
            md += ["**Details:**", "  \n".join(
                rec["changeInLegalFrameworkAdditionalInfo"].strip().splitlines())]
    if rec.get("targetStakeholders"):
        md += ["## Targeted Stakeholder(s)",
               "\n".join(f"- {s.strip()}" for s in rec["targetStakeholders"])]
    return "\n\n".join(md) + "\n"


# ---------------------------------------------------------------- download

def download_site():
    """Content shared by all missions. Returns (missions, recommendations, labels)."""
    site = RAW / "_site"
    print("Site-wide content")
    index = get_json("hateoas-index")
    translations = get_json("api/translations?lang=en")
    references = {name: get_json(f"api/referencedata/{name}") for name in REFERENCES}
    years = get_json("api/missions/years")
    for name, data in [("hateoas-index", index), ("translations_en", translations),
                       ("years", years), *((f"reference_{n}", r) for n, r in references.items())]:
        write_json(site / f"{name}.json", data)

    missions = get_pages("api/missions", {})
    recommendations = get_pages("api/recommendations/search", {"electionsYears": years})
    write_json(site / "missions_list.json", missions)
    write_json(site / "recommendations_list.json", recommendations)

    write(site / "userguide.pdf", request("help/userguide.pdf", is_pdf))
    welcome = re.sub(r"</(p|h\d|li)>", "\n\n", translations["public.welcome.message"])
    welcome = re.sub(r'<a [^>]*href="([^"]+)"[^>]*>(.*?)</a>', r"[\2](\1)", welcome)
    welcome = html.unescape(re.sub(r"<[^>]+>", "", welcome)).strip()
    write(site / "home.md", f"# EU Election Missions\n\nSource: {BASE}home\n\n{welcome}\n")

    def export(kind, criteria, name):
        path = site / f"{name}.xlsx"
        write(path, request(f"api/{kind}/download?size=50&sort=-year,country", is_xlsx,
                            {"searchCriteria": criteria}))
        write(path.with_suffix(".md"), xlsx_to_md(path, name.replace("_", " ")))
        sheet = openpyxl.load_workbook(path)["Search Results"]
        return sum(r[0] is not None for r in sheet.iter_rows(min_row=2, values_only=True))

    got = export("missions", {"electionsYears": years}, "missions_search_export")
    if got != len(missions):
        problem(f"missions search export has {got} rows, expected {len(missions)}")
    # One request for all recommendations makes the server time out, so they go year by year.
    per_year = collections.Counter(r["year"] for r in recommendations)
    for year, expected in sorted(per_year.items()):
        got = export("recommendations", {"electionsYears": [year]},
                     f"recommendations_search_export_{year}")
        if got != expected:
            problem(f"recommendations search export {year} has {got} rows, expected {expected}")
    return missions, recommendations, Labels(translations, references)


def download_mission(listed, folders, labels):
    folder = RAW / folders[listed["id"]]
    mission = get_json(f"api/missions/{listed['id']}")
    check_fields("mission", mission, mission["title"])
    write_json(folder / "mission.json", mission)
    export = folder / "mission_export.xlsx"
    write(export, request(f"api/missions/{mission['id']}/download", is_xlsx))
    write(export.with_suffix(".md"), xlsx_to_md(export, f"{mission['title']} - Export"))

    recommendations = None
    # The site answers 403 for missions that do not advertise this link; they have no section.
    if any(l["rel"] == "public::recommendation::list" for l in mission["_links"]):
        rows = get_json(f"api/missions/{mission['id']}/recommendations")
        write_json(folder / "recommendations.json", rows)
        rows.sort(key=lambda r: (r["recommendationNumber"] or 0, r["id"]))
        numbers = collections.Counter(r["recommendationNumber"] for r in rows)
        recommendations = []
        for row in rows:
            number = row["recommendationNumber"]
            stem = f"{number:02d}" if number is not None else "none"
            if numbers[number] > 1:
                stem += f"__{row['id']}"
            recommendations.append((row, stem))
            rec = get_json(f"api/recommendations/{row['id']}")
            check_fields("recommendation", rec, mission["title"])
            target = folder / "recommendations"
            write_json(target / f"{stem}.json", rec)
            write(target / f"{stem}.md", recommendation_md(rec, mission, labels))
            write(target / f"{stem}_export.xlsx",
                  request(f"api/recommendations/{row['id']}/download", is_xlsx))

    documents = mission["missionDocuments"] or []
    names = file_names(documents)
    write(folder / "mission.md",
          mission_md(mission, listed, names, recommendations, folders, labels))

    entries = []
    for d in documents:
        check_fields("document", d, mission["title"])
        path = folder / "documents" / names[d["uuid"]]
        url = f"api/mission-documents/download/{d['uuid']}/direct"
        try:
            if not (path.exists() and path.stat().st_size == d["sizeInBytes"]):
                write(path, request(url, lambda body: len(body) > 0))
            body = path.read_bytes()
            if len(body) != d["sizeInBytes"]:
                problem(f"{path.relative_to(RAW)}: {len(body)} bytes, "
                        f"site says {d['sizeInBytes']}")
            if not is_pdf(body):
                problem(f"{path.relative_to(RAW)}: not a PDF (starts with {body[:8]!r})")
        except (RuntimeError, OSError) as exc:
            problem(f"{mission['title']} / {d['name']}: {exc}")
            continue
        entries.append({"mission_id": mission["id"], "folder": folder.name,
                        "file": f"documents/{path.name}", "published_name": d["name"],
                        "type": d["type"], "type_label": labels.text(d["label"]),
                        "issue_date": d["issueDate"], "bytes": len(body),
                        "sha256": hashlib.sha256(body).hexdigest(), "url": BASE + url})
    return {"mission": mission, "documents": len(documents), "entries": entries,
            "recommendations": len(recommendations or [])}


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--limit", type=int, help="only the first N missions (for testing)")
    parser.add_argument("--workers", type=int, default=5)
    args = parser.parse_args()

    missions, recommendations, labels = download_site()
    folders = folder_names(missions, labels)
    todo = missions[:args.limit]
    print(f"{len(missions)} missions and {len(recommendations)} recommendations on the site, "
          f"downloading {len(todo)} missions")

    results = []
    with cf.ThreadPoolExecutor(args.workers) as pool:
        jobs = {pool.submit(download_mission, m, folders, labels): m for m in todo}
        for done, job in enumerate(cf.as_completed(jobs), 1):
            name = folders[jobs[job]["id"]]
            try:
                result = job.result()
            except Exception as exc:  # keep going, and report it at the end
                problem(f"{name}: {type(exc).__name__}: {exc}")
                continue
            results.append(result)
            print(f"[{done}/{len(todo)}] {name}: {len(result['entries'])}/{result['documents']} "
                  f"documents, {result['recommendations']} recommendations", flush=True)

    entries = sorted((e for r in results for e in r["entries"]),
                     key=lambda e: (e["folder"], e["file"]))
    if args.limit is None:
        write_json(RAW / "manifest.json", {
            "source": BASE + "home",
            "downloaded_at": datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds"),
            "missions": len(results), "documents": entries})
        got = sum(r["recommendations"] for r in results)
        if got != len(recommendations):
            problem(f"{got} recommendations downloaded, the site lists {len(recommendations)}")
        extra = {p.name for p in RAW.iterdir() if p.is_dir()} - set(folders.values()) - {"_site"}
        if extra:
            problem(f"folders that no longer match a mission on the site: {sorted(extra)}")

    print(f"\n{len(results)}/{len(todo)} missions, {len(entries)} documents "
          f"({sum(e['bytes'] for e in entries) / 1e9:.2f} GB), "
          f"{sum(r['recommendations'] for r in results)} recommendations")
    if problems:
        print(f"{len(problems)} PROBLEM(S):")
        for p in problems:
            print(" -", p)
        return 1
    print("Complete, no problems.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
