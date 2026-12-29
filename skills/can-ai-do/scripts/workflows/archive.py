"""Replay the discovered 7-Zip workflow with synthetic data only."""

import json
import os
import subprocess
import sys
import time
import winreg
import zipfile
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(os.environ.get("CAN_AI_DO_HOME", Path.home() / ".can-ai-do"))


def snapshot(root):
    return {
        p.relative_to(root).as_posix(): p.read_bytes()
        for p in root.rglob("*")
        if p.is_file()
    }


def execute():
    with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\7-Zip") as k:
        exe = Path(winreg.QueryValueEx(k, "Path")[0]) / "7z.exe"
    folder = ROOT / "evidence" / datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")
    src = folder / "input"
    src.mkdir(parents=True)
    print(folder, flush=True)
    files = {
        "项目 A/资料/测试 01.txt": "Can AI Do It? 中文测试\n".encode(),
        "项目 A/汇总.csv": "品名,数量\n样例,42\n".encode(),
        "empty.txt": b"",
        "sample.bin": bytes(range(256)),
    }
    for name, data in files.items():
        file = src / name
        file.parent.mkdir(parents=True, exist_ok=True)
        file.write_bytes(data)
    steps = []

    def call(*args, expected=0):
        proc = subprocess.run(
            [str(exe), *args, "-sccUTF-8"],
            cwd=src,
            timeout=30,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            encoding="utf8",
            errors="replace",
        )
        steps.append(dict(args=proc.args[1:], code=proc.returncode, output=proc.stdout))
        (folder / "steps.json").write_text(
            json.dumps(steps, ensure_ascii=False, indent=2), encoding="utf8"
        )
        if proc.returncode != expected:
            raise RuntimeError(proc.stdout)
        return proc.stdout

    start = time.monotonic()
    version = (
        call("a", "-tzip", "-mcu=on", "../result.zip", ".").strip().split(" : ")[0]
    )
    call("t", "../result.zip")
    call("x", "../result.zip", "-o../restored")
    archive = folder / "result.zip"
    raw = archive.read_bytes()
    (folder / "truncated.zip").write_bytes(raw[: len(raw) // 2])
    negative = call("t", "../truncated.zip", expected=2)
    if not negative.strip():
        raise ValueError("Unexpected failure type")
    with zipfile.ZipFile(archive) as z:
        entries = [i for i in z.infolist() if not i.is_dir()]
        if (
            z.testzip()
            or len(entries) != len(files)
            or {i.filename: z.read(i) for i in entries} != files
        ):
            raise ValueError("ZIP paths, bytes or CRC mismatch")
    if snapshot(src) != files or snapshot(folder / "restored") != files:
        raise ValueError("Input or restored tree mismatch")
    elapsed = round(time.monotonic() - start, 3)
    tested = datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")
    result = dict(
        elapsed=elapsed,
        solution_id="7zip-zip-utf8-cli",
        tested_at=tested,
        passed=True,
        software_version=version,
        files={n: len(b) for n, b in files.items()},
        verified=[
            "CRC",
            "ZIP paths and bytes",
            "restored paths and bytes",
            "source unchanged",
            "truncation rejected",
        ],
        exit_codes=[step["code"] for step in steps],
    )

    def save(name, value):
        (folder / name).write_text(
            json.dumps(value, indent=2, ensure_ascii=False), encoding="utf8"
        )

    save("readback.json", result)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf8")
    execute()
