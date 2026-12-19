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
WEEK = "Неделя"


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


def passed_share(start: date, end: date, today: date) -> float:
    """Доля рабочих дней периода, прошедших к концу сегодняшнего дня."""
    if today < start:
        return 0.0
    if today >= end:
        return 1.0
    total = len(pd.bdate_range(start, end))
    return len(pd.bdate_range(start, today)) / total if total else 1.0


def product_name(key: str) -> str:
    return cfg.get("product_names", {}).get(key, key)


def product_cell(key: str) -> str:
    return ui.esc(product_name(key))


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
    top = float(grouped["sum"].max()) or 1.0
    rows = [[product_cell(key), str(int(row["size"])), norm_text(key), ui.num(row["sum"]),
             ui.track(float(row["sum"]) / top)] for key, row in grouped.iterrows()]
    return ui.table(
        [("Продукт", ""), ("Продаж", "n"), ("Баллов за продажу", "n"), ("Начислено", "n"), ("Доля от лидера", "wide")], rows,
        ["Всего", str(len(part)), "", ui.num(part["Баллы KPI"].sum()), ""])


def kpi_cards(fact: float, sales_count: int, plan_now: float | None, plan_period: float | None,
              completion: float | None, last_card: str,
              no_plan: str = "загрузите книгу квартального плана") -> str:
    """Факт, план на сегодня, выполнение и четвёртая карточка, которая зависит от экрана."""
    cards = [ui.kpi("Факт", ui.num(fact), "баллов, " + ui.plural(sales_count, "продажа", "продажи", "продаж"))]
    if plan_now is None:
        cards += [ui.kpi("План на сегодня", "–", no_plan),
                  ui.kpi("Выполнение", "–", "нет плана для сравнения")]
    else:
        cards.append(ui.kpi("План на сегодня", ui.num(plan_now),
                            f"к {min(max(today, start_date), end_date):%d.%m}, из {ui.num(plan_period)} на весь период"))
        if completion is None:
            cards.append(ui.kpi("Выполнение", "–", "период ещё не начался"))
        else:
            css = ui.tone(completion, threshold)
            cards.append(ui.kpi("Выполнение", ui.percent(completion),
                                f"отклонение {ui.num(fact - plan_now, True)} баллов", css,
                                ui.track(completion / 100, css)))
    return ui.kpis(*cards, last_card)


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
    st.header("Данные")
    uploads = st.file_uploader(
        "Выгрузки по продуктам и план", type=["xlsx"], accept_multiple_files=True,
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

# ---------------------------------------------------------------- Шапка с фильтрами
quarter_name = f"{ROMAN[(quarter_start.month - 1) // 3 + 1]} квартал {quarter_start.year}"
page_title = ui.title("KPI сотрудников", f"{quarter_name}, "
                      + ui.plural(int(quarter_days), "рабочий день", "рабочих дня", "рабочих дней"))
topbar = st.container(key="topbar")


def issues_html() -> str:
    if not issues:
        return ui.note("Замечаний к файлам нет.")
    return ui.table([("Файл", "name"), ("Замечание", "")], [[ui.esc(n), ui.esc(t)] for n, t in issues])


if sales.empty:
    topbar.html(page_title)
    if not plan.empty:
        st.html(ui.warning(f"План прочитан: {ui.plural(len(plan), 'сотрудник', 'сотрудника', 'сотрудников')}. "
                           "Теперь добавьте выгрузки по продуктам, чтобы появился отчёт."))
    if issues:
        st.html(ui.panel(ui.heading("Продаж в загруженных файлах не найдено"), issues_html()))
    st.html(ui.panel(
        ui.heading("Загрузите файлы"),
        ui.note("Нажмите «Выбрать файлы .xlsx» на панели слева и выделите все книги сразу: выгрузки по продуктам "
                "и квартальный план. Программа сама определит, где что. Недостающие файлы можно добавить позже."),
        '<div style="height:16px"></div>',
        ui.table(
            [("Продукт", ""), ("В имени файла должно быть", ""), ("Баллов за продажу", "n")],
            [[product_cell(key),
              ui.esc(" или ".join(f"«{term}»" for term in cfg.get("product_keywords", {}).get(key, []))),
              norm_text(key)] for key in cfg.get("points", {})]),
        ui.note("Имя книги с квартальным планом может быть любым. "
                "Баллы и названия продуктов меняются в config.json рядом с программой.")))
    st.stop()

# Один сотрудник = один ключ: в выгрузках и плане ФИО записаны по-разному.
people: dict[str, tuple[str, str]] = {}
for key, original in zip(sales["Сотрудник ключ"], sales["Сотрудник исходный"]):
    people.setdefault(key, split_unit(original))
if not plan.empty:
    for key, original in zip(plan["Сотрудник ключ"], plan["Сотрудник плана"]):
        people[key] = split_unit(original)
people_order = sorted(people, key=lambda key: people[key][0])

month_names = cfg.get("plan_months", ["Октябрь", "Ноябрь", "Декабрь"])
month_numbers = cfg.get("plan_month_numbers", {})
period_options = [quarter_name, *month_names, WEEK]
# Поле с датами недели появляется только для недели: число колонок известно заранее из состояния фильтра.
week_mode = st.session_state.get("period") == WEEK
with topbar:
    widths = [2, 1.2, 1.8, 2.4] if week_mode else [2.2, 1.6, 3.2]
    columns = st.columns(widths, vertical_alignment="bottom")
    columns[0].html(page_title)
    period_choice = columns[1].selectbox("Период", period_options, key="period")
    staff_col = columns[-1]

start_date, end_date, period_days = quarter_start, quarter_end, quarter_days
period_kind = "Квартал"

# Неделя открывается на последних продажах квартала, а не на пустом периоде.
sale_days = sales["Дата"].dt.date
sale_days = sale_days[sale_days.between(quarter_start, quarter_end)]
base_day = sale_days.max() if not sale_days.empty else min(max(date.today(), quarter_start), quarter_end)

if period_choice in month_names:
    period_kind = "Месяц"
    if period_choice not in month_numbers:
        st.error("Для выбранного месяца укажите номер месяца в config.json.")
        st.stop()
    month = int(month_numbers[period_choice])
    start_date = date(quarter_start.year, month, 1)
    end_date = date(quarter_start.year, month, calendar.monthrange(quarter_start.year, month)[1])
    period_days = float(plan_calendar.get("month_days", {}).get(
        period_choice, cfg.get("plan_days_by_month", {}).get(period_choice, 0)))
elif period_choice == WEEK:
    period_kind = WEEK
    monday = base_day - timedelta(days=base_day.weekday())
    picked = columns[2].date_input("Даты недели", value=(monday, monday + timedelta(days=6)), format="DD.MM.YYYY")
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

# План на сегодня — часть плана периода по прошедшим рабочим дням. Считает тот же compare_plan.
today = date.today()
days_now = period_days * passed_share(start_date, end_date, today)
comparison = pd.DataFrame()
period_targets: dict[str, float] = {}
if not plan.empty:
    full = compare_plan(view, plan, cfg, period_days, quarter_days)
    period_targets = dict(zip(full["Сотрудник ключ"], full["План периода баллы"].astype(float)))
    comparison = compare_plan(view, plan, cfg, days_now, quarter_days)
    comparison = comparison[comparison["Сотрудник ключ"].isin(selected_keys)]
has_plan = not comparison.empty

people_rows: list[dict] = []
for _, row in comparison.iterrows():
    target = float(row["План периода баллы"])
    people_rows.append({
        "key": row["Сотрудник ключ"], "fact": float(row["Факт баллы"]), "plan": target, "sales": int(row["Продаж"]),
        "period_plan": period_targets.get(row["Сотрудник ключ"], 0.0),
        "quarter": float(row["План квартал баллы"]),
        "completion": float(row["Выполнение %"]) if target > 0 else None,
        "delta": float(row["Отклонение баллы"]) if target > 0 else None})
# Те, у кого есть продажи, но нет строки в плане, тоже должны быть видны.
planned = {row["key"] for row in people_rows}
for key, group in view[~view["Сотрудник ключ"].isin(planned)].groupby("Сотрудник ключ"):
    people_rows.append({"key": key, "fact": float(group["Баллы KPI"].sum()), "plan": None, "sales": len(group),
                        "period_plan": None, "quarter": None, "completion": None, "delta": None})

total_fact = float(view["Баллы KPI"].sum())
total_plan = float(comparison["План периода баллы"].sum()) if has_plan else 0.0
total_period_plan = sum(r["period_plan"] or 0.0 for r in people_rows)
team_completion = total_fact / total_plan * 100 if total_plan > 0 else None
period_label = quarter_name if period_kind == "Квартал" else f"{start_date:%d.%m.%Y} – {end_date:%d.%m.%Y}"

if issues:
    st.html(ui.warning(f"{ui.plural(len(issues), 'замечание', 'замечания', 'замечаний')} к загруженным файлам. "
                       "Подробности на вкладке «Проверка файлов»."))

team_tab, person_tab, detail_tab, files_tab = st.tabs(["Команда", "Сотрудник", "Расшифровка баллов", "Проверка файлов"])

# ---------------------------------------------------------------- Команда
with team_tab:
    rated = [r for r in people_rows if r["completion"] is not None]
    behind = [r for r in rated if r["completion"] < threshold]
    near = [r for r in behind if ui.tone(r["completion"], threshold) == "near"]
    if rated:
        caption = (f"ниже {ui.num(threshold)}% плана на сегодня"
                   + (f", из них {len(near)} близко к плану" if near else ""))
        last_card = ui.kpi("Отстают от плана", f"{len(behind)} из {len(rated)}", caption,
                           "bad" if behind else "ok")
    else:
        last_card = ui.kpi("Отстают от плана", "–", "нет плана для сравнения")
    st.html(kpi_cards(total_fact, len(view), total_plan if has_plan else None, total_period_plan,
                      team_completion, last_card))

    staff_sheet = st.container(key="sheet_staff")
    title_col, sort_col = staff_sheet.columns([3, 1], vertical_alignment="bottom")
    title_col.html(ui.heading("Сотрудники", period_label))
    sort_options = {"По начисленным баллам": lambda r: (-r["fact"], people[r["key"]][0]),
                    "По фамилии": lambda r: people[r["key"]][0]}
    if has_plan:
        sort_options = {
            "Сначала отстающие": lambda r: (r["completion"] is None, r["completion"] or 0, people[r["key"]][0]),
            "Сначала лучшие": lambda r: (r["completion"] is None, -(r["completion"] or 0), people[r["key"]][0]),
            **sort_options}
    order = sort_col.selectbox("Порядок", list(sort_options), label_visibility="collapsed")

    if people_rows:
        rows = []
        for r in sorted(people_rows, key=sort_options[order]):
            cells = [person_cell(r["key"])]
            if has_plan:
                cells += [
                    ui.progress(r["completion"], threshold), ui.num(r["fact"]),
                    ui.num(r["plan"]) if r["plan"] is not None else "–",
                    ui.num(r["delta"], True) if r["delta"] is not None else "–",
                    str(r["sales"]), ui.status(r["completion"], threshold)]
            else:
                cells += [ui.num(r["fact"]), str(r["sales"])]
            rows.append(cells)
        if has_plan:
            columns = [("Сотрудник", "name"), ("Выполнение", "wide"), ("Факт", "n"), ("План на сегодня", "n"),
                       ("Отклонение", "n"), ("Продаж", "n"), ("Статус", "st")]
        else:
            columns = [("Сотрудник", "name"), ("Факт", "n"), ("Продаж", "n")]
        staff_sheet.html(ui.table(columns, rows))
        if has_plan:
            staff_sheet.html(ui.note(
                f"Выполнение считается от плана на сегодня. Зелёный — от {ui.num(threshold)}%, "
                f"янтарный — от {ui.num(ui.NEAR_PERCENT)}%, красный — ниже."))
    else:
        staff_sheet.html(ui.note("За выбранный период продаж не найдено."))
        if plan.empty:
            staff_sheet.html(ui.note("Чтобы увидеть процент выполнения, добавьте к выгрузкам книгу квартального плана."))

    if period_kind != WEEK:
        quarter_plan = float(comparison["План квартал баллы"].sum()) if has_plan else None
        st.html(ui.panel(
            ui.heading("По неделям", "баллы"),
            ui.weeks_chart(week_rows(view, quarter_plan, start_date, end_date), threshold)))

    if not view.empty:
        st.html(ui.panel(ui.heading("По продуктам", period_label), product_table(view)))

# ---------------------------------------------------------------- Сотрудник
with person_tab:
    available = [key for key in people_order if key in selected_keys]
    with_sales = set(view["Сотрудник ключ"])
    default = next((i for i, key in enumerate(available) if key in with_sales), 0)
    person_sheet = st.container(key="sheet_person")
    pick_col, _ = person_sheet.columns([1, 2])
    person = pick_col.selectbox("Сотрудник", available, index=default, format_func=lambda key: people[key][0])
    mine = view[view["Сотрудник ключ"] == person]
    record = next((r for r in people_rows if r["key"] == person), None) or {
        "fact": 0.0, "plan": None, "completion": None, "delta": None, "quarter": None, "period_plan": None}
    unit = people[person][1]
    person_sheet.html(ui.heading(people[person][0], (f"{unit}, " if unit else "") + period_label))

    if record["quarter"] is not None:
        weekly = record["quarter"] * float(cfg.get("weekly_workdays", 5)) / quarter_days
        last_card = ui.kpi("Статус", ui.status(record["completion"], threshold),
                           f"план на квартал {ui.num(record['quarter'])}, на неделю {ui.num(weekly)} баллов")
    else:
        last_card = ui.kpi("Статус", ui.status(None, threshold), "сотрудника нет в книге плана")
    st.html(kpi_cards(record["fact"], len(mine), record["plan"], record["period_plan"], record["completion"], last_card,
                      "сотрудника нет в книге плана" if not plan.empty else "загрузите книгу квартального плана"))

    if period_kind != WEEK:
        st.html(ui.panel(
            ui.heading("По неделям", "баллы"),
            ui.weeks_chart(week_rows(mine, record["quarter"], start_date, end_date), threshold)))
    if mine.empty:
        st.html(ui.panel(ui.note("За выбранный период у сотрудника нет продаж.")))
    else:
        st.html(ui.panel(ui.heading("За что начислены баллы"), product_table(mine)))
        st.html(ui.panel(ui.heading("Продажи"), ui.table(
            [("Дата", ""), ("Продукт", ""), ("Баллы", "n"), ("Файл", "")],
            [[f"{row['Дата']:%d.%m.%Y}", product_cell(row["Продукт"]), ui.num(row["Баллы KPI"]),
              f"<small>{ui.esc(row['Файл источника'])}</small>"] for _, row in mine.sort_values("Дата").iterrows()])))

# ---------------------------------------------------------------- Расшифровка
with detail_tab:
    heading = ui.heading("Баллы по сотрудникам и продуктам", period_label)
    if view.empty:
        st.html(ui.panel(heading, ui.note("За выбранный период продаж не найдено.")))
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
        st.html(ui.panel(heading, ui.table(
            [("Сотрудник", "name")]
            + [(f"{product_cell(p)}<small>× {ui.num(cfg['points'][p])} за продажу</small>", "n") for p in products]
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
                     str(len(frame)), dates, f'<span class="bad-text">{outside}</span>' if outside else "0"])
    st.html(ui.panel(ui.heading("Загруженные выгрузки"), ui.table(
        [("Файл", "name"), ("Продукт", ""), ("Принято строк", "n"), ("Даты продаж", ""), ("Вне квартала", "n")], rows)))
    if outside_total:
        st.html(ui.warning(
            f"Вне квартала {quarter_start:%d.%m.%Y} – {quarter_end:%d.%m.%Y}: "
            f"{ui.plural(outside_total, 'продажа', 'продажи', 'продаж')}. В квартальный итог они не входят."))
    st.html(ui.panel(ui.heading("Замечания"), issues_html()))
