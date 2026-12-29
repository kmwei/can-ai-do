"""Offline catalog. Reports are data, never sources of executable commands."""

import argparse
import json
import os
import re
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
HOME = Path(os.environ.get("CAN_AI_DO_HOME", Path.home() / ".can-ai-do")).resolve()
# The allowlist is deliberately separate from contributor-controlled metadata.
WORKFLOWS = {
    "excel-1": "excel.py",
    "access-orders": "access.py",
    "7zip-zip": "archive.py",
}
FIELDS = {
    "task",
    "software",
    "title",
    "method",
    "version",
    "status",
    "acceptance",
    "observed",
    "steps",
    "platform",
    "tested_at",
}


def read(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def validate(report):
    if not isinstance(report, dict) or set(report) != FIELDS:
        raise ValueError("Expected exactly these fields: " + ", ".join(sorted(FIELDS)))
    if not all(
        isinstance(v, str) and 0 < len(v.strip()) <= 1600 for v in report.values()
    ):
        raise ValueError("Expected nonempty strings up to 1600 characters")
    if not re.fullmatch(r"[a-z0-9][a-z0-9-]{0,79}", report["task"]):
        raise ValueError("Invalid task ID")
    if report["status"] not in ("passed", "partial", "failed", "blocked"):
        raise ValueError("Invalid status")
    datetime.fromisoformat(report["tested_at"].replace("Z", "+00:00"))
    return report


def store(report):
    import hashlib

    validate(report)
    raw = json.dumps(report, ensure_ascii=False, sort_keys=True, indent=2) + "\n"
    key = hashlib.sha256(raw.encode()).hexdigest()
    path = HOME / "reports" / (key + ".json")
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        with path.open("x", encoding="utf8", newline="\n") as f:
            f.write(raw)
    except FileExistsError:
        if read(path) != report:
            raise
    return path


def catalog(local=False):
    tasks = {}
    for path in sorted((ROOT / "catalog").glob("*.json")):
        group = read(path)
        for item in group["tasks"]:
            key = item["id"]
            if key in tasks:
                raise ValueError("Duplicate task " + key)
            tasks[key] = dict(
                **item,
                software=group["software"],
                aliases=group["aliases"],
                reports=[],
                workflow=key in WORKFLOWS,
            )
    folders = [("bundled", ROOT / "reports")]
    if local:
        folders.append(("local", HOME / "reports"))
    for source, folder in folders:
        for file in sorted(folder.glob("*.json")):
            r = validate(read(file))
            key = r["task"]
            task = tasks.setdefault(
                key,
                dict(
                    id=key,
                    title=r["title"],
                    zh="",
                    software=r["software"],
                    aliases=[],
                    methods=[],
                    reports=[],
                    workflow=False,
                ),
            )
            if task["software"] != r["software"]:
                raise ValueError("Task ID conflict " + key)
            if r["method"] not in task["methods"]:
                task["methods"].append(r["method"])
            if not any(all(old[k] == r[k] for k in FIELDS) for old in task["reports"]):
                task["reports"].append(dict(**r, source=source))
    for task in tasks.values():
        task["reports"].sort(
            key=lambda r: datetime.fromisoformat(
                r["tested_at"].replace("Z", "+00:00")
            ).timestamp(),
            reverse=True,
        )
        task["latest_status"] = (
            task["reports"][0]["status"] if task["reports"] else "untested"
        )
    return tasks


def search(query="", local=False):
    tokens = query.casefold().split()
    return [
        t
        for t in catalog(local).values()
        if all(
            q
            in " ".join(
                [
                    t["id"],
                    t["title"],
                    t["software"],
                    t["zh"],
                    *t["aliases"],
                    *t["methods"],
                ]
            ).casefold()
            for q in tokens
        )
    ]


def register(r):
    task = catalog(True).get(validate(r)["task"])
    if task and task["software"] != r["software"]:
        raise ValueError("Choose another task ID")
    return store(r)


def replay(key):
    if sys.platform != "win32":
        raise RuntimeError("These fixtures require Windows")
    if key not in WORKFLOWS:
        raise ValueError("No built-in fixture")
    import tempfile

    (HOME / "runs").mkdir(parents=True, exist_ok=True)
    run = Path(tempfile.mkdtemp(dir=HOME / "runs"))
    env = dict(os.environ, CAN_AI_DO_HOME=str(run), PYTHONUTF8="1")
    subprocess.run(
        [sys.executable, "-B", str(HERE / "workflows" / WORKFLOWS[key])],
        env=env,
        check=True,
        stdout=sys.stderr,
    )
    (evidence,) = (run / "evidence").glob("*/readback.json")
    data = read(evidence)
    if key == "excel-1":
        ok = (
            data["reopened_readonly"]
            and data["total"] == 172800
            and data["units"] == 960
            and data["unsaved_recalculation"] == 172980
        )
    else:
        ok = data["passed"] is True
    if not ok:
        raise ValueError("Readback failed")
    template = read(ROOT / "reports" / (key + ".json"))
    if key == "excel-1":
        observed = f"{len(data['formulas'])} formulas. Units {data['units']}, total {data['total']}, temporary recalculation {data['unsaved_recalculation']}."
    elif key == "7zip-zip":
        observed = f"{len(data['files'])} files matched. Exit codes including truncated input: {data['exit_codes']}."
    else:
        observed = f"DAO rejected duplicate and orphan inserts. Totals in cents after rollback and reopening: {[row[2] for row in data['reopened']]}."
    report = dict(
        template,
        observed=observed,
        version=data.get("software_version") or data["version"],
        tested_at=datetime.now(timezone.utc).isoformat(),
        platform="Windows",
        status="passed",
    )
    return dict(report=str(register(report)), evidence=str(evidence))


def main():
    p = argparse.ArgumentParser(description=__doc__)
    sub = p.add_subparsers(dest="command", required=True)
    s = sub.add_parser("search")
    s.add_argument("query", nargs="?", default="")
    s.add_argument("--public", action="store_true", help="Exclude local records")
    sub.add_parser("run").add_argument("task", choices=sorted(WORKFLOWS))
    for name in ("learn", "validate"):
        sub.add_parser(name).add_argument("file", type=Path)
    e = sub.add_parser("export")
    e.add_argument("task")
    e.add_argument("destination", type=Path)
    args = p.parse_args()
    if args.command == "search":
        out = search(args.query, not args.public)
    elif args.command == "run":
        out = replay(args.task)
    elif args.command == "learn":
        out = {"stored": str(register(read(args.file)))}
    elif args.command == "validate":
        out = validate(read(args.file))
    else:
        rows = [
            r for r in catalog(True)[args.task]["reports"] if r["source"] == "local"
        ]
        if not rows:
            p.error("No local report")
        with args.destination.open("x", encoding="utf8") as f:
            json.dump(
                {k: v for k, v in rows[0].items() if k in FIELDS},
                f,
                ensure_ascii=False,
                indent=2,
            )
        out = {
            "export": str(args.destination),
            "review": "Review every field before sharing.",
        }
    print(json.dumps(out, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf8")
    main()
