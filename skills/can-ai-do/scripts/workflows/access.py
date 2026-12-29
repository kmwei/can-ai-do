"""Create a fresh Access fixture and verify constraints, rollback and persisted data."""

import json
import os
import sys
import time
from datetime import datetime, timezone
from pathlib import Path

import pywintypes
import win32com.client as com

if __name__ != "__main__":
    raise ImportError("Run the isolated Access fixture as a script")

sys.stdout.reconfigure(encoding="utf8")
root = Path(os.environ.get("CAN_AI_DO_HOME", Path.home() / ".can-ai-do"))
out = root / "evidence" / datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")
out.mkdir(parents=True)
file = out / "订单验证.accdb"
print(out, flush=True)


def write(name, data):
    (out / name).write_text(
        json.dumps(data, ensure_ascii=False, indent=2), encoding="utf8"
    )


def require(ok, msg):
    if not ok:
        raise ValueError(msg)


def rows(db, sql):
    rs = db.OpenRecordset(sql, 4)
    result = []
    try:
        while not rs.EOF:
            result.append([rs.Fields.Item(i).Value for i in range(rs.Fields.Count)])
            rs.MoveNext()
        return result
    finally:
        rs.Close()


def insert(db, row):
    db.Execute(
        "INSERT INTO Sales (SaleID,ClientID,Cents) VALUES (%d,%d,%d)" % tuple(row), 128
    )


def reject(db, engine, row, code):
    try:
        insert(db, row)
    except pywintypes.com_error:
        errors = [
            (engine.Errors.Item(i).Number, engine.Errors.Item(i).Description)
            for i in range(engine.Errors.Count)
        ]
        print("Constraint check", code, flush=True)
        if code not in [n for n, _ in errors]:
            raise
        return errors
    raise ValueError("Invalid row accepted")


clients = [[1, "青山书店"], [2, "湖畔文具"], [3, "星光书屋"]]
sales = [[101, 1, 12550], [102, 2, 8900], [103, 1, 15000], [104, 1, 7500]]
expected = [[i, n, sum(r[2] for r in sales if r[1] == i)] for i, n in clients]
query = """SELECT c.ClientID, c.ClientName, IIf(Count(s.SaleID)=0,0,Sum(s.Cents)) AS TotalCents
FROM Clients AS c LEFT JOIN Sales AS s ON c.ClientID=s.ClientID
GROUP BY c.ClientID,c.ClientName ORDER BY c.ClientID"""
name = "客户订单汇总"
start = time.monotonic()
a = com.DispatchEx("Access.Application")
try:
    version = f"{a.Name} {a.Version} build {a.Build}"
    a.NewCurrentDatabase(str(file))
    db = a.CurrentDb()
    engine = a.DBEngine
    db.Execute(
        "CREATE TABLE Clients (ClientID LONG PRIMARY KEY, ClientName TEXT(80) NOT NULL)",
        128,
    )
    db.Execute(
        "CREATE TABLE Sales (SaleID LONG PRIMARY KEY, ClientID LONG NOT NULL, Cents LONG NOT NULL, CONSTRAINT fkClient FOREIGN KEY (ClientID) REFERENCES Clients (ClientID))",
        128,
    )
    for i, n in clients:
        db.Execute(f"INSERT INTO Clients VALUES ({i},'{n}')", 128)
    for row in sales:
        insert(db, row)
    db.CreateQueryDef(name, query)
    initial = rows(db, name)
    print(initial, flush=True)
    require(initial == expected, "initial totals")
    duplicate = reject(db, engine, [101, 1, 100], 3022)
    orphan = reject(db, engine, [105, 99, 100], 3201)
    ws = engine.Workspaces.Item(0)
    ws.BeginTrans()
    try:
        insert(db, [106, 3, 250])
        temporary = rows(db, name)
        require(
            temporary == expected[:2] + [[3, clients[2][1], 250]], "temporary totals"
        )
    finally:
        ws.Rollback()
    require(rows(db, name) == expected, "rollback")
    ws = engine = db = None
    a.CloseCurrentDatabase()
    a.OpenCurrentDatabase(str(file))
    db = a.CurrentDb()
    actual = rows(db, name)
    saved = rows(db, "SELECT SaleID, ClientID, Cents FROM Sales ORDER BY SaleID")
    require(
        actual == expected and saved == sales and sum(r[2] for r in actual) == 43950,
        "persisted rows",
    )
    sql = db.QueryDefs.Item(name).SQL
    db = None
    a.CloseCurrentDatabase()
finally:
    a.Quit(2)
elapsed = round(time.monotonic() - start, 3)
stamp = datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")
key = "access-orders-dao"
result = dict(
    elapsed=elapsed,
    passed=True,
    solution_id=key,
    tested_at=stamp,
    version=version,
    sales=saved,
    expected=expected,
    reopened=actual,
    duplicate=duplicate,
    orphan=orphan,
    temporary=temporary,
    total_cents=43950,
    sql=sql,
)
write("readback.json", result)
print("Access checks passed", flush=True)
