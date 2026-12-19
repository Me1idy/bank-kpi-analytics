"""Local archive for processed KPI report snapshots (never stores source workbooks)."""
from __future__ import annotations

from datetime import datetime
from contextlib import contextmanager
import json
import os
from pathlib import Path
import sqlite3

import pandas as pd

SALES_COLUMNS = [
    "Сотрудник исходный", "Сотрудник", "Сотрудник ключ", "Дата",
    "Продукт", "Баллы KPI", "Файл источника",
]
PLAN_COLUMNS = ["Сотрудник плана", "Сотрудник ключ", "План квартал баллы"]


def default_db_path() -> Path:
    """Keep the archive in the user's local app data, outside the project/repository."""
    override = os.environ.get("BANK_KPI_REPORTS_DB")
    if override:
        return Path(override)
    base = os.environ.get("LOCALAPPDATA")
    if not base:
        base = str(Path.home() / ".local" / "share")
    return Path(base) / "BankKPIAnalytics" / "reports.sqlite3"


def _connect(path: Path) -> sqlite3.Connection:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(path, timeout=30)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("""
        CREATE TABLE IF NOT EXISTS reports (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            saved_at TEXT NOT NULL,
            metadata_json TEXT NOT NULL
        )
    """)
    connection.execute("""
        CREATE TABLE IF NOT EXISTS report_sales (
            report_id INTEGER NOT NULL REFERENCES reports(id) ON DELETE CASCADE,
            employee_raw TEXT NOT NULL,
            employee TEXT NOT NULL,
            employee_key TEXT NOT NULL,
            sale_date TEXT NOT NULL,
            product TEXT NOT NULL,
            points REAL NOT NULL,
            source_file TEXT NOT NULL
        )
    """)
    connection.execute("""
        CREATE TABLE IF NOT EXISTS report_plan (
            report_id INTEGER NOT NULL REFERENCES reports(id) ON DELETE CASCADE,
            employee_plan TEXT NOT NULL,
            employee_key TEXT NOT NULL,
            quarter_points REAL NOT NULL
        )
    """)
    connection.execute("CREATE INDEX IF NOT EXISTS idx_report_sales_id ON report_sales(report_id)")
    connection.execute("CREATE INDEX IF NOT EXISTS idx_report_plan_id ON report_plan(report_id)")
    return connection


@contextmanager
def _database(path: Path):
    connection = _connect(path)
    try:
        with connection:
            yield connection
    finally:
        connection.close()


def list_reports(path: Path | None = None) -> list[dict]:
    path = Path(path or default_db_path())
    if not path.exists():
        return []
    with _database(path) as connection:
        rows = connection.execute(
            "SELECT id, title, saved_at, metadata_json FROM reports ORDER BY saved_at DESC, id DESC"
        ).fetchall()
    reports = []
    for row in rows:
        metadata = json.loads(row["metadata_json"])
        reports.append({
            "id": int(row["id"]),
            "title": row["title"],
            "saved_at": row["saved_at"],
            "period": metadata.get("period_choice", ""),
            "period_start": metadata.get("start_date", ""),
            "period_end": metadata.get("end_date", ""),
            "sales_count": int(metadata.get("sales_count", 0)),
            "employee_count": int(metadata.get("employee_count", 0)),
            "file_count": int(metadata.get("file_count", 0)),
        })
    return reports


def save_report(
    title: str,
    metadata: dict,
    sales: pd.DataFrame,
    plan: pd.DataFrame,
    path: Path | None = None,
) -> int:
    """Save only processed KPI rows and plan totals; source Excel bytes are discarded."""
    path = Path(path or default_db_path())
    clean_title = " ".join(str(title).split())
    if not clean_title:
        raise ValueError("Укажите название отчёта.")

    safe_metadata = dict(metadata)
    safe_metadata["sales_count"] = int(len(sales))
    sales_staff = set(sales["Сотрудник ключ"].astype(str)) if not sales.empty else set()
    plan_staff = set(plan["Сотрудник ключ"].astype(str)) if not plan.empty else set()
    safe_metadata["employee_count"] = len(sales_staff | plan_staff)
    safe_metadata["file_count"] = len(safe_metadata.get("files", [])) + bool(safe_metadata.get("plan_file_name"))
    now = datetime.now().astimezone().isoformat(timespec="seconds")

    with _database(path) as connection:
        cursor = connection.execute(
            "INSERT INTO reports(title, saved_at, metadata_json) VALUES (?, ?, ?)",
            (clean_title, now, json.dumps(safe_metadata, ensure_ascii=False)),
        )
        report_id = int(cursor.lastrowid)

        sale_rows = []
        if not sales.empty:
            for record in sales[SALES_COLUMNS].itertuples(index=False, name=None):
                raw_name, name, key, when, product, points, source = record
                sale_rows.append((
                    report_id, str(raw_name), str(name), str(key),
                    pd.Timestamp(when).isoformat(), str(product), float(points), str(source),
                ))
        connection.executemany(
            "INSERT INTO report_sales VALUES (?, ?, ?, ?, ?, ?, ?, ?)", sale_rows
        )

        plan_rows = []
        if not plan.empty:
            for employee, key, points in plan[PLAN_COLUMNS].itertuples(index=False, name=None):
                plan_rows.append((report_id, str(employee), str(key), float(points)))
        connection.executemany("INSERT INTO report_plan VALUES (?, ?, ?, ?)", plan_rows)

    return report_id


def load_report(report_id: int, path: Path | None = None) -> dict:
    path = Path(path or default_db_path())
    with _database(path) as connection:
        row = connection.execute(
            "SELECT id, title, saved_at, metadata_json FROM reports WHERE id = ?", (int(report_id),)
        ).fetchone()
        if row is None:
            raise KeyError(f"Сохранённый отчёт {report_id} не найден.")
        sales_rows = connection.execute(
            "SELECT employee_raw, employee, employee_key, sale_date, product, points, source_file "
            "FROM report_sales WHERE report_id = ? ORDER BY sale_date, employee_key", (int(report_id),)
        ).fetchall()
        plan_rows = connection.execute(
            "SELECT employee_plan, employee_key, quarter_points FROM report_plan "
            "WHERE report_id = ? ORDER BY employee_key", (int(report_id),)
        ).fetchall()

    sales = pd.DataFrame([tuple(r) for r in sales_rows], columns=SALES_COLUMNS)
    if not sales.empty:
        sales["Дата"] = pd.to_datetime(sales["Дата"], errors="coerce")
        sales["Баллы KPI"] = pd.to_numeric(sales["Баллы KPI"], errors="coerce").fillna(0.0)
    else:
        sales["Дата"] = pd.to_datetime(pd.Series(dtype="datetime64[ns]"))
        sales["Баллы KPI"] = pd.Series(dtype="float64")

    plan = pd.DataFrame([tuple(r) for r in plan_rows], columns=PLAN_COLUMNS)
    if not plan.empty:
        plan["План квартал баллы"] = pd.to_numeric(plan["План квартал баллы"], errors="coerce").fillna(0.0)
    else:
        plan["План квартал баллы"] = pd.Series(dtype="float64")

    return {
        "id": int(row["id"]),
        "title": row["title"],
        "saved_at": row["saved_at"],
        "metadata": json.loads(row["metadata_json"]),
        "sales": sales,
        "plan": plan,
    }
