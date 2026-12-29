"""Build the Excel report and the email text. Flow 3 (reporter) runs this.

The flow writes the queue rows it hasn't reported yet, and the open ones it last reported before
today, to a text file, one per line, with
~~ between the values. This sorts them, fills in templates/report_template.xlsx, saves
the workbook, and prints JSON for the flow:

    new_count      finished lines and unread PDFs in this report. 0 means don't send.
    mail_subject, mail_body, workbook
    line_ids, pdf_names_sql   what to mark as reported once the email is sent
Uses only what comes with Python. An .xlsx file is a zip of XML, so it is filled in directly.
"""
import argparse
import html
import json
import sys
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from pathlib import Path

DECIDE, FIX, FAILED, CHECK, RULES, WAITING, PDF, STILL_OPEN, CLOSED = range(9)
OUTCOMES = {DECIDE: ("Needs a decision", "A person decides what to do with this line"),
            FIX: ("Fix the note", "A person fixes the note. The text is on the Notes sheet."),
            FAILED: ("Robot could not finish", "Put it back with retry_line.ps1, or work it by hand"),
            CHECK: ("Check before use", "Someone reads the note or action before it is used"),
            RULES: ("Settled by rules", "Enter the action in the billing system. No review needed."),
            WAITING: ("Not worked yet", "Run the performer"),
            PDF: ("PDF not read", "Enter it by hand, or fix the PDF and run the dispatcher again"),
            STILL_OPEN: ("Open from an earlier report", "Nobody has answered these yet"),
            CLOSED: ("Closed by a person", "Enter the action in the billing system")}
# The columns a person fills in on the "Needs a person" sheet. read_reviews.py looks for these names.
ANSWER, NOTE, KNOWN = "Your action", "Your note", "Could the robot have known?"
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MAX_IN_EMAIL = 25
SEPARATOR = "~~"


def rows_from(path: str, columns: int) -> list:
    """Read the rows the flow saved. A line break inside the last value is joined back on."""
    rows = []
    for text in Path(path).read_text(encoding="utf-8-sig").splitlines():
        parts = text.split(SEPARATOR, columns - 1)
        if len(parts) == columns:
            rows.append(parts)
        elif rows and text.strip():
            rows[-1][-1] += " " + text.strip()
        elif text.strip():
            raise ValueError(f"The flow saved {len(parts)} values per row and this script needs {columns}. "
                             "Paste the newest version of the flow from the flows folder.")
    return rows


def to_fix(result: dict) -> list:
    """What is wrong with the note. Who chose the action isn't something to fix."""
    reasons = result["review_reasons"]
    return [r for r in reasons if r != "The model chose the action"] or reasons


def sort_line(status: str, reason: str, result: dict | None) -> tuple:
    """Which outcome a queue row belongs to, and why."""
    if status in ("New", "InProgress"):
        return WAITING, "Waiting in the queue"
    if status == "Reviewed":
        return CLOSED, reason
    if status == "Failed":
        return FAILED, reason or "No reason was saved"
    if result is None:
        return FAILED, "The queue says it was worked, but its saved result is missing"
    if result["status"] == "business_exception":
        return DECIDE, result["error"]
    if result["review"] == "flagged":
        return FIX, "; ".join(to_fix(result))
    return (CHECK if result["review"] == "routine" else RULES), result["reason"]


def build(queue: list, pdfs: list, results: Path) -> dict:
    """Sort every row into the four sheets."""
    counts, billed = dict.fromkeys(OUTCOMES, 0), dict.fromkeys(OUTCOMES, 0.0)
    person, notes, lines, ids = [], [], [], []
    items = [(row, json.loads(row[3])) for row in queue]
    for (number, reference, status, _, days, seen, chosen, answer_note, reason), item in sorted(items, key=lambda i: -float(i[1]["billed"])):
        saved = results / (reference.replace("|", "_line_") + ".json")
        result = json.loads(saved.read_text(encoding="utf-8")) if saved.exists() and status in ("Done", "NeedsPerson") else None
        outcome, why = sort_line(status, reason, result)
        amount = float(item["billed"])
        count_as = STILL_OPEN if seen == "1" and outcome in (DECIDE, FIX, FAILED) else outcome
        counts[count_as] += 1
        billed[count_as] += amount
        if outcome != WAITING:
            ids.append(number)
        name, todo = OUTCOMES[outcome]
        if outcome == CLOSED:
            why = answer_note or "No note"
        action = (chosen if outcome == CLOSED else (result or {}).get("action", "")).replace("_", " ").capitalize()
        procedure = f"{item['code']} {item['description']}"
        lines.append([reference, name, item["claim_number"], item["patient_name"], procedure, item["dos"], amount,
                      item["reason_codes"], action, why])
        if outcome in (DECIDE, FIX, FAILED):
            person.append([reference, name, item["claim_number"], item["patient_name"], procedure, item["dos"], amount,
                           item["reason_codes"], why, todo, int(days) if days.isdigit() else None, "", "", ""])
        if result and result.get("note_body"):
            ready = "Read before sending" if outcome == CHECK else f"Fix first: {why}"
            notes.append([reference, ready, item["claim_number"], item["patient_name"], action, amount,
                          result["note_heading"], result["note_body"]])
    for file, reason in pdfs:
        counts[PDF] += 1
        person.append([file, OUTCOMES[PDF][0], "", "", "", "", None, "", reason, OUTCOMES[PDF][1], None, "", "", ""])
    notes.sort(key=lambda note: not note[1].startswith("Fix"))
    summary = [[OUTCOMES[o][0], counts[o], None if o == PDF else billed[o], OUTCOMES[o][1]] for o in OUTCOMES if counts[o]]
    return {"counts": counts, "ids": ids, "person": person, "notes": notes, "lines": lines, "summary": summary}


def many(number: int, noun: str) -> str:
    return f"{number} {noun}" + ("" if number == 1 else "s")


def write_email(report: dict) -> tuple:
    """The subject says how it went. The body starts with what needs a person. No patient names."""
    counts = report["counts"]
    manual = counts[DECIDE] + counts[FIX] + counts[FAILED]
    worked = manual + counts[CHECK] + counts[RULES]
    unread = counts[PDF]
    news = []
    if manual:
        news.append(f"{manual} of {many(worked, 'line')} {'needs' if manual == 1 else 'need'} a person")
    elif worked:
        news.append(f"{many(worked, 'line')} worked, none need a person")
    if unread:
        news.append(f"{many(unread, 'PDF')} not read")
    if counts[STILL_OPEN]:
        news.append(f"{counts[STILL_OPEN]} still open")
    if counts[CLOSED]:
        news.append(f"{counts[CLOSED]} closed by a person")
    subject = "EOB denials: " + ", ".join(news)

    parts = ['<div style="font-family:Calibri,Arial,sans-serif;font-size:15px;color:#222">']
    if not report["person"]:
        parts.append("<p><b>Nothing new needs to be processed by hand.</b></p>")
    else:
        opening = [f"{many(manual, 'line')} {'needs' if manual == 1 else 'need'} to be processed by hand"] if manual else []
        opening += [f"{many(unread, 'PDF')} {'was' if unread == 1 else 'were'} not read"] if unread else []
        old = counts[STILL_OPEN]
        opening += [f"{many(old, 'line')} from an earlier report {'has' if old == 1 else 'have'} no answer yet"] if old else []
        parts.append(f"<p><b>{', and '.join(opening)}.</b></p><table style=\"border-collapse:collapse;font-size:14px\"><tr>")
        for name in ("Claim line", "Claim number", "Billed", "Denial", "Why", "What to do"):
            parts.append(f'<th style="padding:6px 10px;border-bottom:2px solid #444;text-align:left">{name}</th>')
        parts.append("</tr>")
        for row in report["person"][:MAX_IN_EMAIL]:
            amount = "" if row[6] is None else f"${row[6]:,.2f}"
            cells = (row[0], row[2], amount, row[7], f"{row[1]}: {row[8]}", row[9])
            parts.append("<tr>" + "".join('<td style="padding:6px 10px;border-bottom:1px solid #ddd;vertical-align:top">'
                                          f"{html.escape(cell)}</td>" for cell in cells) + "</tr>")
        parts.append("</table>")
        if len(report["person"]) > MAX_IN_EMAIL:
            parts.append(f"<p>{len(report['person']) - MAX_IN_EMAIL} more are on the Needs a person sheet.</p>")
        if manual or old:
            parts.append("<p><b>To answer:</b> fill in the yellow columns on the Needs a person sheet and use Save As to put "
                         "the workbook in data\\reviewed. Leave a line blank if you haven't decided. It will be listed again.</p>")
    rest = []
    drafted = sum(note[1] == "Read before sending" for note in report["notes"])
    if drafted:
        rest.append(f"{many(drafted, 'drafted note')} to read before sending. The text is on the Notes sheet.")
    if counts[CHECK] > drafted:
        rest.append(f"{many(counts[CHECK] - drafted, 'line')} where the AI model chose the action. Check before use.")
    if counts[CLOSED]:
        rest.append(f"{many(counts[CLOSED], 'line')} closed by a person. The action still has to be entered in the "
                    "billing system.")
    if counts[RULES]:
        rest.append(f"{many(counts[RULES], 'line')} settled by rules, no review needed. The robot doesn't post to the "
                    "billing system, so the action still has to be entered.")
    if counts[WAITING]:
        rest.append(f"{many(counts[WAITING], 'line')} still waiting for the performer.")
    if rest:
        parts.append("<p>The rest:</p><ul>" + "".join(f"<li>{line}</li>" for line in rest) + "</ul>")
    parts.append("<p>Every line is in the attached workbook.</p></div>")
    return subject, "".join(parts)


def column(number: int) -> str:
    return chr(ord("A") + number)  # the report never has more than 26 columns


def fill_sheet(xml: bytes, rows: list) -> bytes:
    """Put rows under the header, keeping the template's formatting."""
    for prefix, uri in (("", NS), ("r", REL)):
        ET.register_namespace(prefix, uri)
    root = ET.fromstring(xml)
    root.attrib.pop("{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable", None)
    data = root.find(f"{{{NS}}}sheetData")
    existing = {int(row.get("r")): row for row in data}
    styles = {cell.get("r").rstrip("0123456789"): cell.get("s") for cell in existing.get(2, [])}
    for place, values in enumerate(rows, 2):
        row = existing.get(place)
        if row is None:
            row = ET.SubElement(data, f"{{{NS}}}row", {"r": str(place)})
        for cell in list(row):
            row.remove(cell)
        for number, value in enumerate(values):
            cell = ET.SubElement(row, f"{{{NS}}}c", {"r": f"{column(number)}{place}"})
            if styles.get(column(number)):
                cell.set("s", styles[column(number)])
            if isinstance(value, (int, float)):
                ET.SubElement(cell, f"{{{NS}}}v").text = repr(round(value, 2))
            elif value:
                cell.set("t", "inlineStr")
                text = ET.SubElement(ET.SubElement(cell, f"{{{NS}}}is"), f"{{{NS}}}t")
                text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                text.text = "".join(c for c in value if c >= " " or c in "\n\t")
    dimension = root.find(f"{{{NS}}}dimension")
    if dimension is not None:
        root.remove(dimension)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def write_workbook(template: Path, target: Path, sheets: dict) -> None:
    with zipfile.ZipFile(template) as source:
        book = ET.fromstring(source.read("xl/workbook.xml"))
        links = {link.get("Id"): link.get("Target") for link in ET.fromstring(source.read("xl/_rels/workbook.xml.rels"))}
        files = {}
        for sheet in book.iter(f"{{{NS}}}sheet"):
            path = links[sheet.get(f"{{{REL}}}id")]
            files[path.lstrip("/") if path.startswith("/") else "xl/" + path] = sheets[sheet.get("name")]
        with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as out:
            for name in source.namelist():
                content = source.read(name)
                out.writestr(name, fill_sheet(content, files[name]) if name in files else content)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", required=True, help="folder of this project")
    args = parser.parse_args()
    root = Path(args.root)
    answer = {"new_count": 0, "problem": ""}
    try:
        report = build(rows_from(root / "data/run/report_lines.txt", 9), rows_from(root / "data/run/report_pdfs.txt", 2),
                       root / "data/results")
        answer["new_count"] = len(report["ids"]) + report["counts"][PDF]
        if answer["new_count"]:
            subject, body = write_email(report)
            folder = root / "data/reports"
            folder.mkdir(parents=True, exist_ok=True)
            workbook = folder / f"EOB denials {datetime.now():%Y-%m-%d %H%M%S}.xlsx"
            empty = {"Needs a person": "Nothing needs to be processed by hand", "Notes": "No notes in this report"}
            write_workbook(root / "templates/report_template.xlsx", workbook,
                           {"Summary": report["summary"], "Needs a person": report["person"] or [[empty["Needs a person"]]],
                            "Notes": report["notes"] or [[empty["Notes"]]], "All lines": report["lines"]})
            workbook.with_suffix(".html").write_text(body, encoding="utf-8")
            names = [f"'{row[0].replace(chr(39), chr(39) * 2)}'" for row in report["person"] if row[1] == OUTCOMES[PDF][0]]
            answer.update(mail_subject=subject, mail_body=body, workbook=str(workbook),
                          line_ids=", ".join(report["ids"]) or "0", pdf_names_sql=", ".join(names) or "''")
    except Exception as error:
        answer = {"new_count": 0, "problem": f"{type(error).__name__}: {error}"}
    print(json.dumps(answer))


if __name__ == "__main__":
    sys.exit(main())
