"""Isolated desktop Excel benchmark for the catalog's sales report task."""

import json
import os
import sys
import winreg
from datetime import datetime, timezone
from importlib.util import find_spec
from pathlib import Path

ROOT = Path(os.environ.get("CAN_AI_DO_HOME", Path.home() / ".can-ai-do"))


def discover():

    progid = "Excel.Application"
    clsid = None
    try:
        clsid = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, progid + r"\CLSID")
        server = winreg.QueryValue(
            winreg.HKEY_CLASSES_ROOT, "CLSID\\" + clsid + r"\LocalServer32"
        )
    except FileNotFoundError:
        server = None

    return dict(
        progid=progid,
        clsid=clsid,
        server=server,
        selected="excel-1-0" if clsid and find_spec("win32com") else None,
    )


def color(h):
    return int.from_bytes(bytes.fromhex(h), "little")


def band(r, bg, fg="FFFFFF"):
    r.Interior.Color = color(bg)
    r.Font.Color = color(fg)
    r.Font.Bold = True


def run():

    route = discover()

    if not route["selected"]:
        raise RuntimeError("No available Excel COM route")
    import win32com.client

    dest = ROOT / "evidence" / datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")
    dest.mkdir(parents=True)
    path = dest / "销售报表.xlsx"
    print(path, flush=True)
    rows = [
        ("一月", 120, 180),
        ("二月", 145, 180),
        ("三月", 135, 180),
        ("四月", 170, 180),
        ("五月", 185, 180),
        ("六月", 205, 180),
    ]
    expected = [q * p for _, q, p in rows]
    app = win32com.client.DispatchEx(route["progid"])
    wb = None
    try:
        if app.Workbooks.Count or app.Visible:
            raise RuntimeError("Expected empty private Excel instance")
        app.DisplayAlerts = False
        app.EnableEvents = False
        app.AutomationSecurity = 3
        version = f"{app.Name} {app.Version} build {app.Build}"
        wb = app.Workbooks.Add(-4167)
        s = wb.Worksheets(1)
        s.Name = "销售概览"
        app.ActiveWindow.DisplayGridlines = False
        area = s.Range("A1:E14")
        area.Font.Name = "微软雅黑"
        area.Font.Size = 11
        area.RowHeight = 26
        area.ColumnWidth = 17
        area.VerticalAlignment = -4108
        area.HorizontalAlignment = -4108
        s.Range("A1:E1").Merge()
        s.Range("A1").Value = "上半年销售报表   /   模拟数据"
        band(s.Range("A1:E1"), "142C49")
        s.Range("A1").Font.Size = 17
        s.Range("A1").RowHeight = 44
        s.Range("A3:E3").Value = (
            ("月份", "销量（件）", "单价（元）", "销售额（元）", "销售占比"),
        )
        band(s.Range("A3:E3"), "137B78")
        s.Range("A4:C9").Value = tuple(rows)
        s.Range("B4:C9").Font.Color = color("235AB8")
        for i in range(4, 10):
            if i % 2 == 0:
                s.Range(f"A{i}:E{i}").Interior.Color = color("ECF5FA")
            s.Cells(i, 4).Formula = f"=B{i}*C{i}"
            s.Cells(i, 5).Formula = f"=D{i}/$D$10"
        s.Range("A10").Value = "合计"
        for col in "BDE":
            s.Range(col + "10").Formula = f"=SUM({col}4:{col}9)"
        band(s.Range("A10:E10"), "D3EFEB", "0A504E")
        s.Range("B4:D10").NumberFormat = "#,##0"
        s.Range("E4:E10").NumberFormat = "0.0%"
        s.Range("A12:E12").Merge()
        s.Range(
            "A12"
        ).Value = "蓝色数字为模拟输入。修改销量或单价后，销售额与占比将重新计算。"
        s.Range("A12").Font.Size = 10
        s.Range("A12").Font.Color = color("52637A")
        app.CalculateFull()
        wb.SaveAs(str(path), 51)
        wb.Close(False)
        wb = app.Workbooks.Open(str(path), 0, True)
        s = wb.Worksheets("销售概览")
        app.CalculateFull()
        actual = [s.Cells(i, 4).Value for i in range(4, 10)]
        total = s.Range("D10").Value
        units = s.Range("B10").Value
        formulas = [s.Cells(i, c).Formula for i in range(4, 10) for c in (4, 5)]
        formulas.extend(s.Range(c + "10").Formula for c in "BDE")
        if (
            actual != expected
            or total != sum(expected)
            or units != sum(r[1] for r in rows)
            or not all(str(f).startswith("=") for f in formulas)
            or any(
                abs(s.Cells(i, 5).Value - expected[i - 4] / total) > 1e-9
                for i in range(4, 10)
            )
            or abs(s.Range("E10").Value - 1) > 1e-9
        ):
            raise ValueError("Reopened workbook does not reconcile")
        s.Range("B4").Value = rows[0][1] + 1
        app.CalculateFull()
        changed = s.Range("D10").Value
        if changed != total + rows[0][2]:
            raise ValueError("Recalculation failed")
    finally:
        try:
            if wb is not None:
                wb.Close(False)
        finally:
            if not app.Visible and app.Workbooks.Count == 0:
                app.Quit()
    report = dict(
        version=version,
        rows=rows,
        monthly=actual,
        units=units,
        total=total,
        formulas=formulas,
        unsaved_recalculation=changed,
        reopened_readonly=True,
    )

    def save(name, data):
        (dest / name).write_text(
            json.dumps(data, ensure_ascii=False, indent=2), encoding="utf8"
        )

    save("readback.json", report)
    print(dest, flush=True)
    print(version, units, total, changed)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf8")
    run()
