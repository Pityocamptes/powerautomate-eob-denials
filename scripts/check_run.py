"""Compare the performer's last run with the answer key.

    python check_run.py

Reads the last run in data/logs/performer.log and the results it saved, prints a summary, and
writes every line to data/run_check.csv. Only works for lines in the agent's test set.
Uses only what comes with Python.
"""
import csv
import json
import re
from collections import Counter
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
LINE = re.compile(r"^(.{19}) (.+\|\d+), try (\d+): (Done|NeedsPerson|Failed|New)\. ")


def last_run(log: Path) -> tuple:
    """The lines worked since the last [START], the last try of each, and when it began and ended."""
    text = log.read_text(encoding="utf-8-sig").splitlines()
    start = max(i for i, row in enumerate(text) if "[START]" in row)
    worked = {}
    for row in text[start:]:
        found = LINE.match(row)
        if found:
            worked[found[2]] = {"try": found[3], "queue": found[4]}
    ended = next((row for row in text[start:] if "[END]" in row), None)
    return worked, text[start][:19], ended


def main() -> None:
    config = json.loads((ROOT / "config.json").read_text(encoding="utf-8-sig"))
    with Path(config["facts_file"]).open(newline="", encoding="utf-8-sig") as f:
        key = {f"{r['file']}|{r['line']}": r for r in csv.DictReader(f)}
    worked, started, ended = last_run(ROOT / "data" / "logs" / "performer.log")
    rows, counts = [], Counter()
    for name, line in worked.items():
        if name not in key or line["queue"] in ("New", "Failed"):
            counts["not finished" if name in key else "not in the test set"] += 1
            continue
        result = json.loads((ROOT / "data" / "results" / (name.replace("|", "_line_") + ".json")).read_text(encoding="utf-8"))
        action, expected = result.get("action", "human"), key[name]
        verdict = ("correct" if action in expected["acceptable_actions"].split("|")
                   else "safe miss" if action == "human" else "WRONG")
        note = result.get("note_body", "")
        counts.update([verdict, line["queue"], *(["note"] if note else []),
                       *(["flagged"] if result.get("review") == "flagged" else [])])
        rows.append({"line": name, "code": expected["reason_codes"], "queue": line["queue"], "tries": line["try"],
                     "action": action, "expected": expected["expected_action"], "verdict": verdict,
                     "decided_by": result.get("decided_by", ""), "review": result.get("review", ""),
                     "seconds": result["seconds"], "reason": result.get("reason") or result.get("error", ""),
                     "note": note})

    print(f"Run started {started}")
    if ended:
        stamp = "%Y-%m-%d %H:%M:%S"
        minutes = (datetime.strptime(ended[:19], stamp) - datetime.strptime(started, stamp)).total_seconds() / 60
        print(f"Finished in {minutes:.1f} minutes. {ended.split('[END] ')[1]}")
    else:
        print("Still running, or it stopped before the end")
    print(f"{len(rows)} lines checked: {counts['correct']} correct, {counts['safe miss']} safe miss, {counts['WRONG']} wrong")
    print(f"{counts['Done']} done, {counts['NeedsPerson']} to a person, {counts['not finished']} not finished, "
          f"{counts['not in the test set']} not in the test set")
    print(f"{counts['note']} notes written, {counts['flagged']} flagged by the checker")
    for row in rows:
        if row["verdict"] != "correct":
            print(f"  [{row['verdict']}] {row['line']} {row['code']}: got {row['action']}, expected {row['expected']}")
    if rows:
        out = ROOT / "data" / "run_check.csv"
        with out.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=list(rows[0]))
            writer.writeheader()
            writer.writerows(rows)
        print(f"Every line is in {out}")


if __name__ == "__main__":
    main()
