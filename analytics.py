"""In-memory Excel parsing, validation, and KPI calculations."""
from __future__ import annotations

from io import BytesIO
import re

import pandas as pd


def normalize(value) -> str:
    text = "" if value is None else str(value)
    return re.sub(r"\s+", " ", text.strip().lower().replace("ё", "е"))


def normalize_employee(value) -> str:
    """Normalize report prefixes such as 'ГФК - ' before matching plan rows."""
    text = re.sub(r"\s+", " ", str(value or "").strip())
    if " - " in text:
        text = text.split(" - ", 1)[1].strip()
    return normalize(text)


def identify_product(filename: str, config: dict) -> str | None:
    name = normalize(filename)
    matches = []
    for key, terms in config.get("product_keywords", {}).items():
        if any(normalize(term) in name for term in terms):
            matches.append(key)
    # Ambiguous abbreviations (for example, 'кс') must never silently pick a product.
    return matches[0] if len(matches) == 1 else None


def _column_type(value: object) -> str:
    name = normalize(value)
    if "дата" in name and any(term in name for term in (
        "подключ", "продаж", "договора", "действия", "договор", "платеж",
    )):
        return "date"
    if "продал" in name or name.endswith("_фио") or "результат_фио" in name:
        return "employee"
    return ""


def _find_header(raw: pd.DataFrame) -> tuple[int, list[object]] | None:
    for row_index in range(min(25, len(raw.index))):
        values = raw.iloc[row_index].tolist()
        kinds = [_column_type(value) for value in values]
        if "employee" in kinds and "date" in kinds:
            return row_index, values
    return None


def parse_sales_workbook(filename: str, content: bytes, config: dict) -> tuple[pd.DataFrame, list[str]]:
    """Parse one product export from bytes. The workbook is never written to disk."""
    issues: list[str] = []
    product = identify_product(filename, config)
    if product is None:
        return pd.DataFrame(), [f"{filename}: не удалось однозначно определить продукт по имени файла."]
    try:
        sheets = pd.read_excel(BytesIO(content), sheet_name=None, header=None, engine="openpyxl")
    except Exception as exc:
        return pd.DataFrame(), [f"{filename}: книга не читается ({type(exc).__name__})."]

    for sheet_name, raw in sheets.items():
        found = _find_header(raw)
        if not found:
            continue
        header_row, header_values = found
        names = []
        used: dict[str, int] = {}
        for index, value in enumerate(header_values):
            label = str(value).strip() if pd.notna(value) else f"column_{index + 1}"
            used[label] = used.get(label, 0) + 1
            names.append(label if used[label] == 1 else f"{label}_{used[label]}")
        data = raw.iloc[header_row + 1:].copy()
        data.columns = names
        employee_cols = [names[i] for i, v in enumerate(header_values) if _column_type(v) == "employee"]
        date_cols = [names[i] for i, v in enumerate(header_values) if _column_type(v) == "date"]
        if not employee_cols or not date_cols:
            continue
        employee_col = employee_cols[0]

        # Some supplied exports append name-only rows after actual sales. Ignore those
        # rows, but keep rows with transaction payload so mandatory-field gaps are reported.
        non_transaction_cols = set(employee_cols + date_cols)
        non_transaction_cols.update(c for c in data.columns if "подразделение" in normalize(c))
        payload_cols = [c for c in data.columns if c not in non_transaction_cols]
        if not payload_cols:
            payload_cols = [c for c in data.columns if c not in set(employee_cols + date_cols)]
        has_payload = data[payload_cols].notna().any(axis=1)
        has_employee = data[employee_col].notna() & data[employee_col].astype(str).str.strip().ne("")
        missing_employee = has_payload & ~has_employee
        if missing_employee.any():
            issues.append(f"{filename} / {sheet_name}: строк с данными, но без сотрудника: {int(missing_employee.sum())}.")
        data = data[has_payload & has_employee].copy()
        data["Сотрудник исходный"] = data[employee_col].astype(str).str.strip()
        data["Сотрудник"] = data["Сотрудник исходный"]
        data["Сотрудник ключ"] = data["Сотрудник исходный"].map(normalize_employee)
        parsed_dates = {
            col: pd.to_datetime(data[col], errors="coerce", dayfirst=True, format="mixed")
            for col in date_cols
        }
        date_col = max(date_cols, key=lambda col: int(parsed_dates[col].notna().sum()))
        if date_col != date_cols[0] and parsed_dates[date_col].notna().any():
            issues.append(f"{filename} / {sheet_name}: использована резервная дата из колонки «{date_col}».")
        data["Дата"] = parsed_dates[date_col]
        invalid_dates = data["Дата"].isna()
        if invalid_dates.any():
            issues.append(f"{filename} / {sheet_name}: строк с продавцом, но неверной/пустой датой: {int(invalid_dates.sum())}.")
            data = data.loc[~invalid_dates].copy()
        if data.empty:
            issues.append(f"{filename} / {sheet_name}: после проверки обязательных полей не осталось строк продаж.")
            continue

        # Source numeric values are checked when present, for audit visibility. KPI is
        # calculated from the editable config, not trusted from a source score column.
        for col in data.columns:
            col_name = normalize(col)
            if any(token in col_name for token in ("балл", "рубли", "сумма", "остаток", "премия")):
                raw_values = data[col]
                parsed = pd.to_numeric(raw_values, errors="coerce")
                invalid = raw_values.notna() & parsed.isna()
                if invalid.any():
                    issues.append(f"{filename} / {sheet_name}: в колонке «{col}» некорректных чисел: {int(invalid.sum())}.")
                data[col] = parsed

        points = config.get("points", {}).get(product)
        if points is None:
            issues.append(f"{filename}: для продукта «{product}» не задан норматив баллов; книга пропущена.")
            return pd.DataFrame(), issues
        data["Продукт"] = product
        data["Баллы KPI"] = float(points)
        data["Файл источника"] = filename
        # Drop client/account identifiers after validation; only employee KPI fields
        # are needed by the dashboard and plan comparison.
        safe_columns = [
            "Сотрудник исходный", "Сотрудник", "Сотрудник ключ", "Дата",
            "Продукт", "Баллы KPI", "Файл источника",
        ]
        return data[safe_columns].reset_index(drop=True), issues

    return pd.DataFrame(), issues + [f"{filename}: не найдены обязательные колонки продавца и даты."]


def parse_plan_workbook(content: bytes, config: dict) -> tuple[pd.DataFrame, list[str], dict]:
    """Parse the supplied quarterly plan workbook (headers on row 9, zero-based 8)."""
    try:
        raw = pd.read_excel(BytesIO(content), sheet_name=0, header=None, engine="openpyxl")
    except Exception as exc:
        return pd.DataFrame(), [f"План: книга не читается ({type(exc).__name__})."], {}

    layout = config.get("plan_columns", {})
    header_row = int(layout.get("header_row_zero_based", 8))
    employee_index = int(layout.get("employee_column_zero_based", 0))
    points_index = int(layout.get("total_points_column_zero_based", 3))
    if len(raw.index) <= header_row or raw.shape[1] <= max(employee_index, points_index):
        return pd.DataFrame(), ["План: структура книги не соответствует настройке config.json."], {}

    # Verify this is a plan sheet instead of interpreting any arbitrary workbook as one.
    header_values = [normalize(v) for v in raw.iloc[header_row].tolist()]
    if not any("фио" in v for v in header_values) or not any("план" in v for v in header_values):
        return pd.DataFrame(), ["План: не распознана строка заголовков с ФИО и планом."], {}

    day_row = config.get("plan_days_row_zero_based", 0)
    month_days = {}
    configured_months = {normalize(name) for name in config.get("plan_months", [])}
    if len(raw.index) > day_row:
        for row_index in range(day_row, min(day_row + 6, len(raw.index))):
            row = raw.iloc[row_index].tolist()
            for i in range(len(row) - 1):
                label = str(row[i]).strip() if pd.notna(row[i]) else ""
                if normalize(label) in configured_months:
                    try:
                        month_days[label] = float(row[i + 1])
                    except (TypeError, ValueError):
                        continue
    try:
        quarter_days = float(raw.iat[day_row, int(config.get("quarter_workdays_column_zero_based", 1))])
    except (TypeError, ValueError, IndexError):
        quarter_days = 0
    if quarter_days <= 0:
        quarter_days = float(config.get("plan_workdays", 0))

    rows = []
    for _, row in raw.iloc[header_row + 1:].iterrows():
        if len(row) <= max(employee_index, points_index):
            continue
        employee = row.iloc[employee_index]
        if pd.isna(employee):
            continue
        employee_name = str(employee).strip()
        if not employee_name or normalize(employee_name) == "итого" or "вакансия" in normalize(employee_name):
            continue
        points = pd.to_numeric(row.iloc[points_index], errors="coerce")
        if pd.isna(points):
            continue
        rows.append({"Сотрудник плана": employee_name,
                     "Сотрудник ключ": normalize_employee(employee_name),
                     "План квартал баллы": float(points)})
    plan = pd.DataFrame(rows)
    if plan.empty:
        return plan, ["План: не найдены строки сотрудников с числовым планом."], {"quarter_days": quarter_days, "month_days": month_days}
    if plan["Сотрудник ключ"].duplicated().any():
        duplicates = plan.loc[plan["Сотрудник ключ"].duplicated(keep=False), "Сотрудник плана"].tolist()
        return pd.DataFrame(), ["План: повторяются сотрудники после нормализации ФИО: " + ", ".join(duplicates)], {"quarter_days": quarter_days, "month_days": month_days}
    return plan, [], {"quarter_days": quarter_days, "month_days": month_days}


def compare_plan(sales: pd.DataFrame, plan: pd.DataFrame, config: dict,
                 period_days: float | None = None,
                 quarter_workdays: float | None = None) -> pd.DataFrame:
    """Return current-period fact, period target, completion and remaining points."""
    fact = sales.groupby("Сотрудник ключ", as_index=False).agg(
        **{"Факт баллы": ("Баллы KPI", "sum"), "Продаж": ("Продукт", "size")})
    result = plan.merge(fact, on="Сотрудник ключ", how="left")
    result["Факт баллы"] = result["Факт баллы"].fillna(0.0)
    result["Продаж"] = result["Продаж"].fillna(0).astype(int)
    quarter_days = float(quarter_workdays or config.get("quarter_workdays", config.get("plan_workdays", 64)))
    days = quarter_days if period_days is None else min(max(float(period_days), 0), quarter_days)
    result["План периода баллы"] = result["План квартал баллы"] * days / quarter_days if quarter_days else 0.0
    result["Выполнение %"] = (result["Факт баллы"] / result["План периода баллы"] * 100).where(
        result["План периода баллы"] > 0, 0.0)
    result["Отклонение баллы"] = result["Факт баллы"] - result["План периода баллы"]
    return result
