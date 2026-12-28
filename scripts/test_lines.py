"""Hand over the generated denials from the agent's test set. Flow 1 runs this if load_test_lines is yes.

The sample PDFs only contain CO-97 denials, which code settles. The generated ones cover the
other codes, so they are what puts the AI model to work. They use the sample claims' numbers
and patients, but they aren't on any PDF.

A line counts as generated if it is in denial_test_lines.csv but not in answer_key_lines.csv.
Prints the same JSON as read_eob.py. Uses only what comes with Python.
"""
import argparse
import csv
import json
from pathlib import Path

from read_eob import FACTS, quoted


def read_csv(path: Path) -> list:
    with path.open(encoding="utf-8-sig", newline="") as source:
        return list(csv.DictReader(source))


def generated(facts_file: Path) -> list:
    folder = facts_file.parent
    on_a_pdf = {(row["file"], row["line"]) for row in read_csv(folder / "answer_key_lines.csv")}
    claims = {row["file"]: row for row in read_csv(folder / "answer_key.csv")}
    items = []
    for row in read_csv(facts_file):
        if (row["file"], row["line"]) in on_a_pdf:
            continue
        claim = claims[row["file"]]
        item = {name: row[name] for name in ("file", "line", "code", "description", "billed", "reason_codes")}
        item |= {name: claim[name] for name in ("claim_number", "patient_name", "member_id", "provider")}
        item |= {"dos": row["dos"], **{name: row[name] or "" for name in FACTS}}
        items.append({"reference_sql": quoted(f"{row['file']}|{row['line']}"), "line_json_sql": quoted(json.dumps(item))})
    return items


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--facts", required=True, help="denial_test_lines.csv in the agent repo")
    args = parser.parse_args()
    try:
        lines = generated(Path(args.facts))
        result = {"status": "ok", "reason": "", "found": len(lines), "lines": lines}
    except Exception as error:
        result = {"status": "stop", "reason": f"{type(error).__name__}: {error}", "found": 0, "lines": []}
    print(json.dumps(result))


if __name__ == "__main__":
    main()
