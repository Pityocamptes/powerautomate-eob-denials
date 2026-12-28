"""Run the denial agent on one queue line. Flow 2 (performer) runs this.

    python run_line.py --agent FOLDER --check
    python run_line.py --agent FOLDER --line line.json --results FOLDER

It starts work_line.py from the agent repo, makes sure the answer belongs to this line,
keeps a copy of the result, and prints one JSON answer for the flow:

    outcome   done          worked, nothing left but a normal read of the note
              needs_person  a decision is needed, or the note has to be fixed
              retry         something broke, such as Ollama not running
              ready         only from --check
Text ending in _sql has its quotes doubled, so it is safe inside an SQL statement.
Uses only what comes with Python.
"""
import argparse
import json
import subprocess
import sys
import tempfile
from pathlib import Path

TIMEOUT = 960  # seconds. work_line.py has its own shorter limits, so this is a last resort.


def run_agent(agent: str, *args: str) -> dict:
    """Start work_line.py and return its result. It writes to a new file, so an old answer can't be read."""
    with tempfile.TemporaryDirectory() as folder:
        out = Path(folder) / "result.json"
        done = subprocess.run([sys.executable, "work_line.py", *args, "--out", str(out)], cwd=agent,
                              capture_output=True, text=True, timeout=TIMEOUT)
        if not out.exists():
            last = (done.stderr.strip().splitlines() or ["no message"])[-1]
            raise RuntimeError(f"work_line.py wrote no result: {last}")
        return json.loads(out.read_text(encoding="utf-8"))


def to_fix(result: dict) -> list:
    """What is wrong with the note. Who chose the action isn't something to fix."""
    reasons = result["review_reasons"]
    return [r for r in reasons if r != "The model chose the action"] or reasons


def judge(result: dict) -> tuple:
    """Turn the agent's status into what the queue should do, and why."""
    if result["status"] == "business_exception":
        return "needs_person", f"Needs a decision: {result['error']}"
    if result["status"] != "success":
        return "retry", result.get("error") or f"Unexpected status {result['status']}"
    if result["review"] == "flagged":
        return "needs_person", "Fix the note: " + "; ".join(to_fix(result))
    return "done", result["reason"]


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--agent", required=True, help="folder of the eob-denial-agent repo")
    parser.add_argument("--check", action="store_true", help="make sure the model is ready")
    parser.add_argument("--line", help="JSON file with one queue line")
    parser.add_argument("--results", help="folder that keeps a copy of every result")
    args = parser.parse_args()
    answer = {"outcome": "retry", "reason": ""}
    action, seconds = "", 0
    try:
        if args.check:
            result = run_agent(args.agent, "--check")
            answer["outcome"] = "ready" if result["status"] == "ready" else "retry"
            answer["reason"] = result.get("error", "")
        else:
            source = Path(args.line).resolve()
            item = json.loads(source.read_text(encoding="utf-8-sig"))
            reference = f"{item['file']}|{item['line']}"
            result = run_agent(args.agent, "--in", str(source))
            if result["reference"] != reference:
                raise RuntimeError(f"The result is for {result['reference']}, not {reference}")
            answer["outcome"], answer["reason"] = judge(result)
            action = result.get("action", "")
            if answer["outcome"] != "retry":
                results = Path(args.results)
                results.mkdir(parents=True, exist_ok=True)
                copy = results / (reference.replace("|", "_line_") + ".json")
                copy.write_text(json.dumps(result, indent=2), encoding="utf-8")
        seconds = result["seconds"]
    except Exception as error:
        answer["reason"] = f"{type(error).__name__}: {error}"
    answer["details"] = f"{action or 'No action'} in {seconds} s. {answer['reason']}"  # for the log
    answer["reason_sql"] = answer["reason"].replace("'", "''")
    print(json.dumps(answer))


if __name__ == "__main__":
    main()
