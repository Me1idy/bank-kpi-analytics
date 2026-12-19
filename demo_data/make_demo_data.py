"""Придуманные выгрузки и план для показа интерфейса.

Берёт тестовые книги из папки проекта как шаблоны (шапки, листы, оформление),
стирает строки и пишет придуманные продажи придуманных сотрудников.
План подбирается так, чтобы на сегодня были видны все три статуса.

Запуск из папки проекта:  .venv\\Scripts\\python.exe demo_data\\make_demo_data.py
"""
from __future__ import annotations

import json
import random
import sys
from datetime import date, timedelta
from pathlib import Path

import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
OUT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
from analytics import _column_type, identify_product  # noqa: E402

random.seed(20261219)
cfg = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
quarter_start = date.fromisoformat(cfg["quarter_start"])
quarter_end = date.fromisoformat(cfg["quarter_end"])
today = min(max(date.today(), quarter_start), quarter_end)

GFK = ["Орлова Мария Сергеевна", "Белов Кирилл Андреевич", "Захарова Ольга Петровна", "Тимофеев Артём Игоревич",
       "Лебедева Ксения Олеговна", "Фомин Дмитрий Викторович", "Соколова Анна Михайловна"]
FK = ["Морозов Павел Евгеньевич", "Кузнецова Ирина Алексеевна", "Гусев Роман Сергеевич", "Ершова Полина Андреевна",
      "Карпов Максим Ильич", "Миронова Екатерина Дмитриевна", "Назаров Глеб Олегович"]
PEOPLE = GFK + FK
# Выполнение плана на сегодня: от перевыполнения до сильного отставания.
RATIOS = [1.24, 1.12, 1.06, 1.01, 0.97, 0.93, 0.89, 0.85, 0.81, 0.74, 0.63, 0.55, 0.44, 0.31]
random.shuffle(RATIOS)
PRODUCT_WEIGHTS = {"sms": 34, "credit_card": 20, "savings_account": 15, "consumer_loan": 12,
                   "insurance": 11, "card_safe": 8}
MONTHS = {10: "окт", 11: "ноя", 12: "дек"}
# Значения из строки-шаблона, которые указывают на настоящий банк и отделение.
NEUTRAL = {"9977": "0000", 'ПАО "Банк "Санкт-Петербург"': "Страховая компания (демо)"}

workdays = [d.date() for d in pd.bdate_range(quarter_start, today)]


def sale_day() -> date:
    # Чуть больше продаж ближе к концу квартала.
    index = int(len(workdays) * random.random() ** 0.85)
    return workdays[min(index, len(workdays) - 1)]


# ---------------------------------------------------------------- Продажи
sales: dict[str, list[tuple[str, date]]] = {key: [] for key in PRODUCT_WEIGHTS}
fact: dict[str, float] = {name: 0.0 for name in PEOPLE}
for name in PEOPLE:
    for _ in range(random.randint(22, 38)):
        product = random.choices(list(PRODUCT_WEIGHTS), weights=list(PRODUCT_WEIGHTS.values()))[0]
        sales[product].append((name, sale_day()))
        fact[name] += float(cfg["points"][product])
total = sum(len(rows) for rows in sales.values())
assert 300 <= total <= 500, total

templates = sorted(p for p in ROOT.glob("*_РАСШИФРОВКА_*.xlsx"))
for path in templates:
    product = identify_product(path.name, cfg)
    wb = openpyxl.load_workbook(path)
    ws = wb.worksheets[0]
    header = [c.value for c in ws[1]]
    template = [c.value for c in ws[2]]
    kinds = [_column_type(v) for v in header]
    lower = [str(v or "").lower() for v in header]
    # Справочник видов кредита лежит под данными в той же колонке: берём оттуда названия.
    kind_col = next((i for i, h in enumerate(lower) if "вид кредита" in h), None)
    kinds_list = [ws.cell(r, kind_col + 1).value for r in range(2, ws.max_row + 1)] if kind_col is not None else []
    kinds_list = [k for k in kinds_list if k]
    ws.delete_rows(2, ws.max_row)
    for row_index, (name, day) in enumerate(sorted(sales[product], key=lambda s: s[1]), start=2):
        row = [NEUTRAL.get(str(v).strip(), v) if v is not None else v for v in template]
        for i, h in enumerate(lower):
            if kinds[i] == "employee":
                row[i] = name
            elif kinds[i] == "date" or h.startswith("дата начала") or h == "дата дкбо":
                row[i] = f"{day:%d.%m.%Y}"
            elif h == "месяц год":
                row[i] = f"{MONTHS[day.month]} {day.year}"
            elif any(t in h for t in ("сумма договора", "остаток", "страховая премия")):
                row[i] = random.randrange(30_000, 600_000, 1_000)
            elif i == kind_col and kinds_list:
                row[i] = random.choice(kinds_list)
        for col, value in enumerate(row, start=1):
            ws.cell(row_index, col, value)
    wb.save(OUT / path.name)
    print(f"{path.name}: {len(sales[product])} продаж")

# ---------------------------------------------------------------- План
total_days = len(pd.bdate_range(quarter_start, quarter_end))
share = len(workdays) / total_days if today < quarter_end else 1.0
plan_path = next(ROOT.glob("4Q План*.xlsx"))
wb = openpyxl.load_workbook(plan_path)
ws = wb.worksheets[0]
ws["A4"] = "Демо: индивидуальные плановые задания, 4 квартал 2026 г. Все ФИО придуманы."
ws["A6"] = "Индивидуальные плановые задания (демо)"
rows = list(range(10, 17)) + list(range(21, 28))
for row, prefix, name, ratio in zip(rows, ["ГФК"] * 7 + ["ФК"] * 7, PEOPLE, RATIOS):
    ws.cell(row, 1, f"{prefix} - {name}")
    ws.cell(row, 4, max(1, round(fact[name] / ratio / share)))
# В строках сотрудников и вакансий остаются только ФИО, общий план (D) и формулы: поштучные
# планы и факты по продуктам из книги-шаблона стираются. Вакансии с планом 0,1 — заглушки.
for row in list(range(10, 19)) + list(range(21, 30)):
    for col in range(2, ws.max_column + 1):
        cell = ws.cell(row, col)
        if col != 4 and cell.value is not None and not str(cell.value).startswith("="):
            cell.value = None
wb.save(OUT / "4Q План демо.xlsx")
print(f"План: {len(PEOPLE)} сотрудников. Всего продаж: {total}. Сегодня: {today:%d.%m.%Y}, прошло {share:.0%} квартала.")
