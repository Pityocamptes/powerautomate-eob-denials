"""Read what people answered in the report workbooks. Flow 4 (reviewer) runs this.

    python read_reviews.py --root FOLDER --agent FOLDER

People fill in the yellow columns of the "Needs a person" sheet and save the workbook in
data/reviewed. This checks each answer against the queue and prints JSON for the flow:

    updates    lines to close: line_id, line_ref, choice, note_sql, details
    rejected   answers that were not used, and why. Nothing changes for these.
    already    answers that were recorded on an earlier run
    unanswered open lines nobody has answered yet

It never changes the queue or a workbook. A blank answer means nobody has decided, so the
line stays open. When a person says the robot could have known better, and the model was the one
that decided, the line is also added to data/overrides_to_add.csv for the agent repo.
Uses only what comes with Python, except to ask the agent repo who decided a line.
"""
import argparse
import csv
import json
import sys
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from pathlib import Path

from build_report import ANSWER, KNOWN, NOTE, NS, REL, rows_from, sort_line

SHEET = "Needs a person"
CHOICES = ("post", "bill_patient", "appeal", "correct_and_resubmit", "write_off")
OPEN = ("NeedsPerson", "Failed")
OVERRIDE_COLUMNS = ["when", "file", "line", "reason_code", "agent_action", "your_action", "decided_by", "note"]


def tidy(text: str) -> str:
    """One line of plain text. ~~ is the separator in the queue files, so it can't be in a note."""
    text = " ".join("".join(c if c >= " " else " " for c in text).split())
    while "~~" in text:
        text = text.replace("~~", "~")
    return text


def text_of(node) -> str:
    """All the text in a cell or shared string. Formatted text is split into several pieces."""
    if node is None:
        return ""
    parts = [t.text or "" for t in node.findall(f"{{{NS}}}t")]
    parts += [t.text or "" for run in node.findall(f"{{{NS}}}r") for t in run.findall(f"{{{NS}}}t")]
    return "".join(parts)


def read_sheet(path: Path) -> list:
    """The rows of the "Needs a person" sheet as dictionaries, whether Excel or the report saved it."""
    with zipfile.ZipFile(path) as book:
        names = book.namelist()
        shared = []
        if "xl/sharedStrings.xml" in names:
            shared = [text_of(item) for item in ET.fromstring(book.read("xl/sharedStrings.xml"))]
        links = {link.get("Id"): link.get("Target") for link in ET.fromstring(book.read("xl/_rels/workbook.xml.rels"))}
        target = next((links[sheet.get(f"{{{REL}}}id")] for sheet in ET.fromstring(book.read("xl/workbook.xml")).iter(f"{{{NS}}}sheet")
                       if sheet.get("name") == SHEET), None)
        if target is None:
            raise ValueError(f'it has no "{SHEET}" sheet')
        sheet = ET.fromstring(book.read(target.lstrip("/") if target.startswith("/") else "xl/" + target))
    rows = []
    for row in sheet.iter(f"{{{NS}}}row"):
        values = {}
        for cell in row.findall(f"{{{NS}}}c"):
            value = cell.findtext(f"{{{NS}}}v") or ""
            if cell.get("t") == "s":
                value = shared[int(value)] if value else ""
            elif cell.get("t") == "inlineStr":
                value = text_of(cell.find(f"{{{NS}}}is"))
            values[cell.get("r").rstrip("0123456789")] = tidy(value)
        rows.append(values)
    header = {name: letter for letter, name in rows[0].items()} if rows else {}
    missing = [name for name in ("Claim line", "Why", ANSWER, NOTE, KNOWN) if name not in header]
    if missing:
        raise ValueError(f"it has no {missing[0]} column, so it may be an older report")
    return [{name: row.get(letter, "") for name, letter in header.items()} for row in rows[1:]]


def model_was_asked(line: dict, agent: str) -> bool:
    """Did the model decide this line, or did a rule? Asks the agent's own code, without the model."""
    class Asked(Exception):
        pass

    class NoModel:
        def invoke(self, prompt):
            raise Asked

    if agent not in sys.path:
        sys.path.append(agent)
    from run_lines import decide
    facts = {name: "" if value is None else str(value).strip() for name, value in line.items()}
    try:
        decide(facts, NoModel())
    except Asked:
        return True
    return False


def save_override(path: Path, row: dict) -> None:
    """Add one override, unless this answer is already in the file."""
    new = not path.exists()
    if not new:
        with path.open(newline="", encoding="utf-8") as f:
            same = ("file", "line", "agent_action", "your_action")
            if any(all(old[k] == row[k] for k in same) for old in csv.DictReader(f)):
                return
    with path.open("a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=OVERRIDE_COLUMNS)
        if new:
            writer.writeheader()
        writer.writerow(row)


def review(root: Path, agent: str) -> dict:
    queue = {}
    for number, reference, status, decided, line_json, reason in rows_from(root / "data/run/review_lines.txt", 6):
        queue[reference] = {"id": number, "status": status, "decided": decided if decided in CHOICES else "",
                            "line": line_json, "reason": reason}
    updates, rejected, already, overrides, undecided = [], [], 0, 0, []
    books = [b for b in (root / "data/reviewed").glob("*.xlsx") if not b.name.startswith("~$")]
    for book in sorted(books, key=lambda b: (b.stat().st_mtime, b.name)):
        def reject(why: str) -> None:
            rejected.append({"details": f"{book.name}: {why}"})
        try:
            rows = read_sheet(book)
        except PermissionError:
            reject("it is open in another program. Close it and run this again.")
            continue
        except (zipfile.BadZipFile, KeyError, ET.ParseError):
            reject("it is damaged or isn't an Excel workbook, so nothing in it was used")
            continue
        except Exception as error:
            reject(f"can't be read, because {error}")
            continue
        for row in rows:
            name, note, answered = row["Claim line"], row[NOTE], row[ANSWER]
            if not answered:
                if note or row[KNOWN]:
                    undecided.append((book.name, name))
                continue
            choice = answered.lower().replace(" ", "_")
            item = queue.get(name)
            if item is None:
                reject(f"{name or 'A row with no claim line'} isn't a line in the queue")
            elif choice not in CHOICES:
                reject(f'{name}: "{answered}" isn\'t one of the choices')
            elif item["decided"]:
                if item["decided"] == choice:
                    already += 1
                else:
                    reject(f"{name}: this says {choice}, but {item['decided']} was already recorded. Nothing was changed.")
            elif item["status"] not in OPEN:
                reject(f"{name} isn't waiting for a person. Its status is {item['status']}.")
            else:
                saved = root / "data/results" / (name.replace("|", "_line_") + ".json")
                worked = item["status"] == "NeedsPerson" and saved.exists()
                result = json.loads(saved.read_text(encoding="utf-8")) if worked else None
                if tidy(sort_line(item["status"], item["reason"], result)[1]) != row["Why"]:
                    reject(f"{name} was worked again after this report was made. Answer it in the newest report.")
                    continue
                agent_choice = "human" if result and result["status"] == "business_exception" else (result or {}).get("action", "")
                details = f"closed by a person as {choice}"
                if row[KNOWN].lower() == "yes" and agent_choice and agent_choice != choice:
                    line = json.loads(item["line"])
                    if model_was_asked(line, agent):
                        save_override(root / "data/overrides_to_add.csv", {
                            "when": datetime.now().isoformat(timespec="seconds"), "file": line["file"], "line": line["line"],
                            "reason_code": line["reason_codes"].split()[0], "agent_action": agent_choice,
                            "your_action": choice, "decided_by": "model", "note": note})
                        overrides += 1
                        details += ". The model got it wrong, so it was saved as an override."
                    else:
                        details += ". A rule decided this one, not the model. Check whether the policy is right."
                updates.append({"line_id": item["id"], "line_ref": name, "choice": choice,
                                "note_sql": note.replace("'", "''"), "details": details})
                item["decided"] = choice  # so a second workbook in this run can't change it
    # Checked last, because another workbook may have answered the line
    for book_name, name in undecided:
        item = queue.get(name)
        if item and item["status"] in OPEN and not item["decided"]:
            rejected.append({"details": f"{book_name}: {name} has something filled in but no action, so it is still open"})
    still_open = sum(item["status"] in OPEN and not item["decided"] for item in queue.values())
    summary = f"{len(updates)} closed by a person, {len(rejected)} not used, {already} already recorded. {still_open} still open."
    if overrides:
        summary += f" Overrides saved: {overrides}."
    if not books:
        summary = (f"No workbooks in data\\reviewed. {still_open} still open. If you saved your answers in data\\reports, "
                   "copy that workbook to data\\reviewed.")
    return {"problem": "", "updates": updates, "rejected": rejected, "already": already, "unanswered": still_open,
            "summary": summary}


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", required=True, help="folder of this project")
    parser.add_argument("--agent", required=True, help="folder of the eob-denial-agent repo")
    args = parser.parse_args()
    try:
        answer = review(Path(args.root), args.agent)
    except Exception as error:
        answer = {"problem": f"{type(error).__name__}: {error}", "updates": [], "rejected": [], "summary": ""}
    print(json.dumps(answer))


if __name__ == "__main__":
    main()
