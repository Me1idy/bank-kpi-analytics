"""Интерфейс отчёта по KPI. Разбор книг и расчёты — в analytics.py, вёрстка — в ui.py."""
from __future__ import annotations

import calendar
import json
from datetime import date, timedelta
from pathlib import Path
import sys

import pandas as pd
import streamlit as st

from analytics import compare_plan, identify_product, parse_plan_workbook, parse_sales_workbook
import ui

SALES_COLUMNS = ["Сотрудник исходный", "Сотрудник", "Сотрудник ключ", "Дата", "Продукт", "Баллы KPI", "Файл источника"]
ROMAN = {1: "I", 2: "II", 3: "III", 4: "IV"}


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def load_config() -> dict:
    with (app_dir() / "config.json").open("r", encoding="utf-8") as file:
        return json.load(file)


def split_unit(name: str) -> tuple[str, str]:
    """«ГФК - Иванов Иван» -> («Иванов Иван», «ГФК»)."""
    unit, separator, person = str(name).partition(" - ")
    return (person.strip(), unit.strip()) if separator else (str(name).strip(), "")


def short_range(start: date, end: date) -> str:
    if start == end:
        return f"{start:%d.%m}"
    return f"{start:%d}–{end:%d.%m}" if start.month == end.month else f"{start:%d.%m}–{end:%d.%m}"


def workdays(start: date, end: date) -> float:
    """Рабочие дни недели, но не больше недельной нормы из config.json."""
    return min(float(cfg.get("weekly_workdays", 5)), float(len(pd.bdate_range(start, end))))


def product_name(key: str) -> str:
    return cfg.get("product_names", {}).get(key, key)


def product_color(key: str) -> str:
    """Цвет закреплён за продуктом и не зависит от фильтров и сортировки."""
    order = list(cfg.get("points", {}))
    index = order.index(key) if key in order else len(ui.PRODUCT_COLORS)
    return ui.PRODUCT_COLORS[index] if index < len(ui.PRODUCT_COLORS) else ui.OTHER_COLOR


def product_cell(key: str) -> str:
    return ui.swatch(product_color(key), product_name(key))


def norm_text(key: str) -> str:
    points = float(cfg.get("points", {}).get(key, 0))
    return ui.num(points) if points else "0 <small>не утверждён</small>"


def person_cell(key: str) -> str:
    name, unit = people[key]
    return ui.esc(name) + (f' <small class="tag">{ui.esc(unit)}</small>' if unit else "")


def week_rows(sales_part: pd.DataFrame, quarter_plan: float | None, start: date, end: date) -> list[dict]:
    """Раскладывает план и факт периода по календарным неделям."""
    rows = []
    monday = start - timedelta(days=start.weekday())
    while monday <= end:
        first, last = max(monday, start), min(monday + timedelta(days=6), end)
        fact = sales_part.loc[sales_part["Дата"].dt.date.between(first, last), "Баллы KPI"].sum()
        plan_value = quarter_plan * workdays(first, last) / quarter_days if quarter_plan is not None else None
        rows.append({"label": short_range(first, last), "fact": float(fact), "plan": plan_value})
        monday += timedelta(days=7)
    return rows


def product_table(part: pd.DataFrame) -> str:
    grouped = part.groupby("Продукт")["Баллы KPI"].agg(["size", "sum"]).sort_values(["sum", "size"], ascending=False)
    top = float(grouped["sum"].max())
    rows = [[product_cell(key), str(int(row["size"])), norm_text(key), ui.num(row["sum"]),
             ui.bar(float(row["sum"]), None, top, color=product_color(key))] for key, row in grouped.iterrows()]
    return ui.table(
        [("Продукт", ""), ("Продаж", "n"), ("Баллов за продажу", "n"), ("Начислено", "n"), ("", "wide")], rows,
        ["Всего", str(len(part)), "", ui.num(part["Баллы KPI"].sum()), ""])


st.set_page_config(page_title="KPI сотрудников", layout="wide", initial_sidebar_state="expanded")
st.markdown(ui.CSS, unsafe_allow_html=True)

try:
    cfg = load_config()
    quarter_start = date.fromisoformat(cfg.get("quarter_start", f"{date.today().year}-01-01"))
    quarter_end = date.fromisoformat(cfg.get("quarter_end", date.today().isoformat()))
    threshold = float(cfg.get("threshold_percent", 100))
except Exception:
    st.error("Не удалось прочитать config.json рядом с программой. Проверьте файл настроек.")
    st.stop()

# ---------------------------------------------------------------- Загрузка файлов
# Книги живут только в памяти процесса: на диск не пишутся и не кэшируются.
with st.sidebar:
    st.header("Файлы")
    uploads = st.file_uploader(
        "Выгрузки и план вместе", type=["xlsx"], accept_multiple_files=True,
        help="Выделите все книги сразу. Продукт определяется по имени файла, план — по содержимому.")

frames: list[pd.DataFrame] = []
file_rows: list[dict] = []
issues: list[tuple[str, str]] = []
seen: set[bytes] = set()
plan_file = None

for upload in uploads or []:
    content = upload.getvalue()
    if content in seen:
        issues.append((upload.name, "Этот файл уже загружен, повтор не учитывается."))
        continue
    seen.add(content)
    product = identify_product(upload.name, cfg)
    # План лежит в том же списке, что и выгрузки: узнаём его по содержимому книги.
    if product is None and not parse_plan_workbook(content, cfg)[0].empty:
        if plan_file is None:
            plan_file = upload
        else:
            issues.append((upload.name, f"Загружено несколько планов, используется «{plan_file.name}»."))
        continue
    frame, found = parse_sales_workbook(upload.name, content, cfg)
    for text in found:
        message = text.removeprefix(upload.name).lstrip(" /:")
        issues.append((upload.name, message[:1].upper() + message[1:]))
    if not frame.empty:
        frames.append(frame)
    file_rows.append({"name": upload.name, "product": product, "frame": frame})

sales = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=SALES_COLUMNS)

plan = pd.DataFrame()
plan_calendar: dict = {}
if plan_file:
    plan, plan_issues, plan_calendar = parse_plan_workbook(plan_file.getvalue(), cfg)
    issues.extend((plan_file.name, text.removeprefix("План: ")) for text in plan_issues)

quarter_days = float(plan_calendar.get("quarter_days") or cfg.get("plan_workdays", 64))

with st.sidebar:
    if uploads:
        loaded: dict[str, int] = {}
        for row in file_rows:
            if row["product"]:
                loaded[row["product"]] = loaded.get(row["product"], 0) + len(row["frame"])
        items = "".join(
            f"<li><span>{ui.esc(product_name(key))}</span>"
            + (f"<span>{ui.plural(loaded[key], 'продажа', 'продажи', 'продаж')}</span>" if key in loaded
               else '<span class="mute">не загружен</span>') + "</li>"
            for key in cfg.get("points", {}))
        items += "<li><span>План</span>" + (
            f"<span>{ui.plural(len(plan), 'сотрудник', 'сотрудника', 'сотрудников')}</span>" if not plan.empty
            else '<span class="mute">не загружен</span>') + "</li>"
        st.html(f'<ul class="r-files">{items}</ul>')
    st.html(ui.note("Файлы обрабатываются в памяти этого компьютера и никуда не отправляются. "
                    "Данные клиентов и номера договоров в отчёт не попадают."))

# ---------------------------------------------------------------- Шапка
quarter_name = f"{ROMAN[(quarter_start.month - 1) // 3 + 1]} квартал {quarter_start.year}"
st.html(f'<div class="r-head"><h1>KPI сотрудников</h1><span>{quarter_name}, '
        f'{ui.plural(int(quarter_days), "рабочий день", "рабочих дня", "рабочих дней")}</span></div>')


def issues_html() -> str:
    if not issues:
        return ui.note("Замечаний к файлам нет.")
    return (ui.table([("Файл", "name"), ("Замечание", "")], [[ui.esc(n), ui.esc(t)] for n, t in issues]))


if sales.empty:
    if not plan.empty:
        st.html(ui.warning(f"План прочитан: {ui.plural(len(plan), 'сотрудник', 'сотрудника', 'сотрудников')}. "
                           "Теперь добавьте в то же поле выгрузки по продуктам, чтобы появился отчёт."))
    if issues:
        st.html(ui.panel(ui.heading("Продаж в загруженных файлах не найдено"), issues_html()))
    st.html(ui.panel(ui.heading("Какие файлы нужны"), ui.note("Нажмите «Выбрать .xlsx» слева и выделите все книги сразу: выгрузки по продуктам и план. "
                    "Программа сама разберётся, где что. Недостающие можно догрузить позже."), ui.table(
        [("Продукт", ""), ("В имени файла должно быть", ""), ("Баллов за продажу", "n")],
        [[product_cell(key),
          ui.esc(" или ".join(f"«{term}»" for term in cfg.get("product_keywords", {}).get(key, []))),
          norm_text(key)] for key in cfg.get("points", {})]), ui.note("Имя книги с квартальным планом может быть любым. "
                    "Баллы и названия продуктов меняются в config.json рядом с программой.")))
    st.stop()

# ---------------------------------------------------------------- Фильтры
# Один сотрудник = один ключ: в выгрузках и плане ФИО записаны по-разному.
people: dict[str, tuple[str, str]] = {}
for key, original in zip(sales["Сотрудник ключ"], sales["Сотрудник исходный"]):
    people.setdefault(key, split_unit(original))
if not plan.empty:
    for key, original in zip(plan["Сотрудник ключ"], plan["Сотрудник плана"]):
        people[key] = split_unit(original)
people_order = sorted(people, key=lambda key: people[key][0])

period_col, detail_col, staff_col = st.container(key="sheet_filters").columns([1.45, 1.15, 1.6])
period_kind = period_col.radio("Период", ["Квартал", "Месяц", "Неделя"], horizontal=True)
start_date, end_date, period_days = quarter_start, quarter_end, quarter_days

# Месяц и неделя открываются на последних продажах квартала, а не на пустом периоде.
sale_days = sales["Дата"].dt.date
sale_days = sale_days[sale_days.between(quarter_start, quarter_end)]
base_day = sale_days.max() if not sale_days.empty else min(max(date.today(), quarter_start), quarter_end)

if period_kind == "Месяц":
    month_names = cfg.get("plan_months", ["Октябрь", "Ноябрь", "Декабрь"])
    month_numbers = cfg.get("plan_month_numbers", {})
    current = [i for i, name in enumerate(month_names) if month_numbers.get(name) == base_day.month]
    chosen_month = detail_col.selectbox("Месяц", month_names, index=current[0] if current else 0)
    if chosen_month not in month_numbers:
        st.error("Для выбранного месяца укажите номер месяца в config.json.")
        st.stop()
    month = int(month_numbers[chosen_month])
    start_date = date(quarter_start.year, month, 1)
    end_date = date(quarter_start.year, month, calendar.monthrange(quarter_start.year, month)[1])
    period_days = float(plan_calendar.get("month_days", {}).get(
        chosen_month, cfg.get("plan_days_by_month", {}).get(chosen_month, 0)))
elif period_kind == "Неделя":
    monday = base_day - timedelta(days=base_day.weekday())
    picked = detail_col.date_input("Даты недели", value=(monday, monday + timedelta(days=6)), format="DD.MM.YYYY")
    picked = picked if isinstance(picked, (tuple, list)) else (picked,)
    if not picked:
        st.html(ui.note("Выберите даты недели."))
        st.stop()
    # Пока выбрана только первая дата, диапазон состоит из одного дня.
    start_date, end_date = min(picked), max(picked)
    if (end_date - start_date).days > 6:
        end_date = start_date + timedelta(days=6)
        st.html(ui.warning(f"Неделя не может быть длиннее семи дней. Показаны {short_range(start_date, end_date)}."))
    period_days = workdays(start_date, end_date)

selected = staff_col.multiselect(
    "Сотрудники", people_order, placeholder="Все сотрудники",
    format_func=lambda key: people[key][0])
selected_keys = set(selected or people_order)

# ---------------------------------------------------------------- Расчёт за период
staff_sales = sales[sales["Сотрудник ключ"].isin(selected_keys)]
view = staff_sales[staff_sales["Дата"].dt.date.between(start_date, end_date)]

comparison = pd.DataFrame()
if not plan.empty:
    comparison = compare_plan(view, plan, cfg, period_days, quarter_days)
    comparison = comparison[comparison["Сотрудник ключ"].isin(selected_keys)]
has_plan = not comparison.empty

people_rows: list[dict] = []
for _, row in comparison.iterrows():
    target = float(row["План периода баллы"])
    people_rows.append({
        "key": row["Сотрудник ключ"], "fact": float(row["Факт баллы"]), "plan": target, "sales": int(row["Продаж"]),
        "quarter": float(row["План квартал баллы"]),
        "completion": float(row["Выполнение %"]) if target > 0 else None,
        "delta": float(row["Отклонение баллы"]) if target > 0 else None})
# Те, у кого есть продажи, но нет строки в плане, тоже должны быть видны.
planned = {row["key"] for row in people_rows}
for key, group in view[~view["Сотрудник ключ"].isin(planned)].groupby("Сотрудник ключ"):
    people_rows.append({"key": key, "fact": float(group["Баллы KPI"].sum()), "plan": None, "sales": len(group),
                        "quarter": None, "completion": None, "delta": None})

total_fact = float(view["Баллы KPI"].sum())
total_plan = float(comparison["План периода баллы"].sum()) if has_plan else 0.0
team_completion = total_fact / total_plan * 100 if total_plan > 0 else None
period_label = quarter_name if period_kind == "Квартал" else f"{start_date:%d.%m.%Y} – {end_date:%d.%m.%Y}"

if issues:
    st.html(ui.warning(f"{ui.plural(len(issues), 'замечание', 'замечания', 'замечаний')} к загруженным файлам. "
                       "Подробности на вкладке «Проверка файлов»."))

team_tab, person_tab, detail_tab, files_tab = st.tabs(["Команда", "Сотрудник", "Расшифровка баллов", "Проверка файлов"])

# ---------------------------------------------------------------- Команда
with team_tab:
    if has_plan:
        done = sum(1 for r in people_rows if r["completion"] is not None and r["completion"] >= threshold)
        gap = total_fact - total_plan
        facts = [("Отклонение от плана", f'<span class="{ui.tone(team_completion, threshold)}">{ui.num(gap, True)}</span>'),
                 ("Выполнили план", f"{done} из {len(people_rows)}"), ("Продаж", str(len(view)))]
    else:
        facts = [("Сотрудников", str(view["Сотрудник ключ"].nunique())), ("Продаж", str(len(view)))]
    st.html(ui.summary(total_fact, total_plan, team_completion, threshold, facts))
    if plan.empty:
        st.html(ui.note("Чтобы увидеть процент выполнения и отставание, добавьте к выгрузкам книгу квартального плана."))

    staff_sheet = st.container(key="sheet_staff")
    title_col, sort_col = staff_sheet.columns([3, 1], vertical_alignment="bottom")
    title_col.html(ui.heading("План и факт по сотрудникам", period_label))
    sort_options = {"По начисленным баллам": lambda r: (-r["fact"], people[r["key"]][0]),
                    "По фамилии": lambda r: people[r["key"]][0]}
    if has_plan:
        sort_options = {
            "Сначала лучшие": lambda r: (r["completion"] is None, -(r["completion"] or 0), people[r["key"]][0]),
            "Сначала отстающие": lambda r: (r["completion"] is None, r["completion"] or 0, people[r["key"]][0]),
            **sort_options}
    order = sort_col.selectbox("Порядок", list(sort_options), label_visibility="collapsed")

    if people_rows:
        scale = max(max(r["fact"], r["plan"] or 0) for r in people_rows)
        rows = []
        for r in sorted(people_rows, key=sort_options[order]):
            css = ui.tone(r["completion"], threshold)
            cells = [person_cell(r["key"]), ui.bar(r["fact"], r["plan"], scale, css), ui.num(r["fact"])]
            if has_plan:
                cells += [
                    ui.num(r["plan"]) if r["plan"] is not None else "–",
                    f'<span class="{css}">{ui.percent(r["completion"])}</span>' if r["completion"] is not None else "–",
                    ui.num(r["delta"], True) if r["delta"] is not None else "–"]
            cells.append(str(r["sales"]))
            if has_plan:
                cells.append(ui.status(r["completion"], threshold))
            rows.append(cells)
        columns = [("Сотрудник", "name"), ("План и факт" if has_plan else "", "wide"), ("Факт", "n")]
        if has_plan:
            columns += [("План", "n"), ("Выполнение", "n"), ("Отклонение", "n")]
        columns.append(("Продаж", "n"))
        if has_plan:
            columns.append(("Статус", "st"))
        staff_sheet.html(ui.table(columns, rows))
        if has_plan:
            staff_sheet.html(ui.note("Серая полоса с чёрной риской показывает план, цветная — начисленные баллы."))
    else:
        staff_sheet.html(ui.note("За выбранный период продаж не найдено."))

    if period_kind != "Неделя":
        quarter_plan = float(comparison["План квартал баллы"].sum()) if has_plan else None
        st.html(ui.panel(
            ui.heading("По неделям", "баллы, серым — недельная часть плана" if has_plan else "баллы"),
            ui.weeks_chart(week_rows(view, quarter_plan, start_date, end_date), threshold)))

    if not view.empty:
        st.html(ui.panel(ui.heading("По продуктам", period_label), product_table(view)))

# ---------------------------------------------------------------- Сотрудник
with person_tab:
    available = [key for key in people_order if key in selected_keys]
    with_sales = set(view["Сотрудник ключ"])
    default = next((i for i, key in enumerate(available) if key in with_sales), 0)
    person = st.selectbox("Сотрудник", available, index=default, format_func=lambda key: people[key][0])
    mine = view[view["Сотрудник ключ"] == person]
    record = next((r for r in people_rows if r["key"] == person), None) or {
        "fact": 0.0, "plan": None, "completion": None, "delta": None, "quarter": None}

    facts = [("Статус", ui.status(record["completion"], threshold))] if has_plan else []
    if record["delta"] is not None:
        facts.append(("Отклонение от плана", ui.num(record["delta"], True)))
    facts.append(("Продаж", str(len(mine))))
    st.html(ui.heading(people[person][0], period_label))
    st.html(ui.summary(record["fact"], record["plan"], record["completion"], threshold, facts))

    if record["quarter"] is not None:
        st.html(ui.note(
            f"План на квартал {ui.num(record['quarter'])}, в пересчёте на неделю "
            f"{ui.num(record['quarter'] * float(cfg.get('weekly_workdays', 5)) / quarter_days)} баллов."))
    if period_kind != "Неделя":
        st.html(ui.panel(
            ui.heading("По неделям", "баллы"),
            ui.weeks_chart(week_rows(mine, record["quarter"], start_date, end_date), threshold)))
    if mine.empty:
        st.html(ui.note("За выбранный период у сотрудника нет продаж."))
    else:
        st.html(ui.panel(ui.heading("За что начислены баллы"), product_table(mine)))
        st.html(ui.panel(ui.heading("Продажи"), ui.table(
            [("Дата", ""), ("Продукт", ""), ("Баллы", "n"), ("Файл", "")],
            [[f"{row['Дата']:%d.%m.%Y}", product_cell(row["Продукт"]), ui.num(row["Баллы KPI"]),
              f"<small>{ui.esc(row['Файл источника'])}</small>"] for _, row in mine.sort_values("Дата").iterrows()])))

# ---------------------------------------------------------------- Расшифровка
with detail_tab:
    title = ui.heading("Баллы по сотрудникам и продуктам", period_label)
    if view.empty:
        st.html(ui.panel(title, ui.note("За выбранный период продаж не найдено.")))
    else:
        products = [key for key in cfg.get("points", {}) if key in set(view["Продукт"])]
        grouped = view.groupby(["Сотрудник ключ", "Продукт"])["Баллы KPI"].agg(["size", "sum"])

        def cell(count: int, points: float) -> str:
            return f"{ui.num(points)} <small>({int(count)} шт.)</small>"

        rows = []
        for key in (k for k in people_order if k in set(view["Сотрудник ключ"])):
            cells = [person_cell(key)]
            for product in products:
                cells.append(cell(*grouped.loc[(key, product)]) if (key, product) in grouped.index else "–")
            own = view[view["Сотрудник ключ"] == key]
            rows.append(cells + [cell(len(own), own["Баллы KPI"].sum())])
        totals = [view[view["Продукт"] == product] for product in products]
        st.html(ui.panel(title, ui.table(
            [("Сотрудник", "name")]
            + [(f"{product_cell(p)}<br><small>× {ui.num(cfg['points'][p])}</small>", "n") for p in products]
            + [("Всего", "n")],
            rows,
            ["Всего"] + [cell(len(t), t["Баллы KPI"].sum()) for t in totals] + [cell(len(view), total_fact)]),
            ui.note("Под названием продукта указано, сколько баллов даёт одна продажа. В скобках — число продаж.")))
        zero = [product_name(p) for p in products if not float(cfg["points"][p])]
        if zero:
            st.html(ui.warning(f"Норматив пока не утверждён, баллы не начисляются: {', '.join(zero)}. "
                               "Задать его можно в config.json."))

# ---------------------------------------------------------------- Проверка файлов
with files_tab:
    rows, outside_total = [], 0
    for item in file_rows:
        frame = item["frame"]
        dates, outside = "–", 0
        if not frame.empty:
            days = frame["Дата"].dt.date
            dates = f"{days.min():%d.%m.%Y} – {days.max():%d.%m.%Y}" if days.min() != days.max() else f"{days.min():%d.%m.%Y}"
            outside = int((~days.between(quarter_start, quarter_end)).sum())
        outside_total += outside
        rows.append([ui.esc(item["name"]), product_cell(item["product"]) if item["product"] else "не определён",
                     str(len(frame)), dates, f'<span class="bad">{outside}</span>' if outside else "0"])
    st.html(ui.panel(ui.heading("Загруженные выгрузки"), ui.table([("Файл", "name"), ("Продукт", ""), ("Принято строк", "n"), ("Даты продаж", ""),
                      ("Вне квартала", "n")], rows)))
    if outside_total:
        st.html(ui.warning(
            f"Вне квартала {quarter_start:%d.%m.%Y} – {quarter_end:%d.%m.%Y}: "
            f"{ui.plural(outside_total, 'продажа', 'продажи', 'продаж')}. В квартальный итог они не входят."))
    st.html(ui.panel(ui.heading("Замечания"), issues_html()))
