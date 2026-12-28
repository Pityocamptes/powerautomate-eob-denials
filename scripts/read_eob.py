"""Turn the text of one EOB into queue lines. Flow 1 (dispatcher) runs this.

Power Automate extracts the text and saves it to a file. This reads the claim and its
service lines, checks that they add up, and prints JSON for the flow:

    status   ok            the lines are ready to queue
             needs_person  the PDF can't be trusted, and reason says why
             stop          a setup problem, so the flow should stop
    lines    reference and line_json for each denied or adjusted line

Text ending in _sql has its quotes doubled, so it is safe inside an SQL statement.
Uses only what comes with Python.
"""
import argparse
import csv
import json
import re
import sys
from datetime import datetime
from decimal import Decimal
from pathlib import Path

MONEY = r"\(?-?\$[\d,]+\.\d\d\)?"
FACTS = ["auth_on_file", "service_urgent", "original_submit_date", "payer_filing_limit_days", "original_paid",
         "modifier_billed", "modifier_expected", "records_available", "remark"]
AMOUNTS = ["billed", "allowed", "paid", "patient_owes"]


class NeedsPerson(Exception):
    """Something on this PDF can't be read or doesn't add up."""


def money(text: str) -> Decimal:
    number = Decimal(re.sub(r"[^\d.]", "", text))
    return -number if "(" in text or "-" in text else number


def find(pattern: str, text: str, name: str) -> str:
    match = re.search(pattern, text, re.M)
    if not match or not match[1].strip():
        raise NeedsPerson(f"{name} can't be read")
    return match[1].strip()


def service_line(code, description, amounts, reasons) -> dict:
    return {"code": code, "description": description.strip(), "amounts": [money(a) for a in amounts],
            "reason_codes": " ".join((reasons or "").upper().replace(",", " ").split())}


def read_acme(text: str):
    claim = {"claim_number": find(r"^Claim Number: (\S+)", text, "Claim number"),
             "patient_name": find(r"^Claim Number: .*?Patient: (.+)$", text, "Patient"),
             "member_id": find(r"^Member ID: (\S+)", text, "Member ID"),
             "provider": find(r"^Member ID: .*?Provider: (.+)$", text, "Provider"),
             "dos": find(r"^Date of Service: (\S+)", text, "Date of service")}
    row = re.compile(rf"^(\w+) (.+?) ({MONEY}) ({MONEY}) ({MONEY}) ({MONEY})(?: (.+))?$")
    lines, totals = [], None
    for text_line in text.splitlines():
        if text_line.startswith("TOTALS"):
            totals = [money(a) for a in re.findall(MONEY, text_line)]
        elif "$" in text_line:
            match = row.match(text_line.strip())
            if not match:
                raise NeedsPerson(f"A service line can't be read: {text_line.strip()}")
            lines.append(service_line(match[1], match[2], match.groups()[2:6], match[7]))
    return claim, lines, totals


def read_summit(text: str):
    claim = {"claim_number": find(r"^Claim # (\S+)", text, "Claim number"),
             "patient_name": find(r"^Statement for:\n(.+)$", text, "Patient"),
             "member_id": find(r"^Member (\S+)$", text, "Member ID"),
             "provider": find(r"^Rendering provider:\n(.+)$", text, "Provider"),
             "dos": find(r"^Service Date (\S+)", text, "Date of service")}
    service = re.compile(rf"^Service \d+: (.+) \(Procedure (\w+)\)\nAmount Charged: ({MONEY}) Plan Allowance: ({MONEY}) "
                         rf"Plan Paid: ({MONEY}) Your Share: ({MONEY})(?:\nAdjustment codes: (.+))?$", re.M)
    lines = [service_line(m[2], m[1], m.groups()[2:6], m[7]) for m in service.finditer(text)]
    expected = len(re.findall(r"^Service \d+:", text, re.M))
    if len(lines) != expected:
        raise NeedsPerson(f"Only {len(lines)} of {expected} service lines can be read")
    totals = [money(find(rf"^{name} ({MONEY})", text, name)) for name in
              ("Total Charged", "Total Allowed", "Total Plan Payment", "Total You May Owe")]
    return claim, lines, totals


def read(text: str):
    """Pick the layout, read it, and refuse anything that doesn't add up."""
    text = "\n".join(line.strip() for line in text.lstrip("\ufeff").splitlines())
    if not text.strip():
        raise NeedsPerson("No text in the PDF. It is probably a scan.")
    if "ACME HEALTH PLAN" in text:
        claim, lines, totals = read_acme(text)
    elif "Summit Mutual Insurance" in text:
        claim, lines, totals = read_summit(text)
    else:
        raise NeedsPerson("The layout isn't Acme or Summit")
    try:
        datetime.strptime(claim["dos"], "%m/%d/%Y")
    except ValueError:
        raise NeedsPerson(f"Date of service can't be read: {claim['dos']}") from None
    if not lines:
        raise NeedsPerson("No service lines found")
    if not totals or len(totals) != 4:
        raise NeedsPerson("The claim totals can't be read")
    for place, name in enumerate(AMOUNTS):
        added = sum(line["amounts"][place] for line in lines)
        if added != totals[place]:
            raise NeedsPerson(f"Total {name.replace('_', ' ')} is {totals[place]} but the lines add up to {added}")
    return claim, lines


def queue_lines(file: str, claim: dict, lines: list, facts_file: str) -> list:
    """One item per line that has a reason code, with the facts an EOB doesn't carry."""
    with open(facts_file, encoding="utf-8-sig", newline="") as source:
        facts = {row["line"]: row for row in csv.DictReader(source) if row["file"] == file}
    items = []
    for number, line in enumerate(lines, 1):
        if not line["reason_codes"]:
            continue  # nothing to decide
        fact = facts.get(str(number), {})
        item = {"file": file, "line": str(number), "code": line["code"], "description": line["description"],
                "billed": f"{line['amounts'][0]:.2f}", "reason_codes": line["reason_codes"], **claim,
                **{name: fact.get(name) or "" for name in FACTS}}
        reference = f"{file}|{number}"
        items.append({"reference_sql": quoted(reference), "line_json_sql": quoted(json.dumps(item))})
    return items


def quoted(text: str) -> str:
    return text.replace("'", "''")


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--text", required=True, help="file with the text Power Automate extracted")
    parser.add_argument("--file", required=True, help="name of the PDF")
    parser.add_argument("--facts", required=True, help="CSV with the facts that aren't on an EOB")
    args = parser.parse_args()
    found = 0
    try:
        claim, lines = read(Path(args.text).read_text(encoding="utf-8-sig"))
        found = len(lines)
        result = {"status": "ok", "reason": "", "lines": queue_lines(args.file, claim, lines, args.facts)}
    except NeedsPerson as problem:
        result = {"status": "needs_person", "reason": str(problem), "lines": []}
    except Exception as error:
        result = {"status": "stop", "reason": f"{type(error).__name__}: {error}", "lines": []}
    result["reason_sql"] = quoted(result["reason"])
    result["found"] = found
    print(json.dumps(result))


if __name__ == "__main__":
    sys.exit(main())
