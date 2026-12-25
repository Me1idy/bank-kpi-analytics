"""Интерфейс отчёта по KPI. Разбор книг и расчёты — в analytics.py, вёрстка и графики — в ui.py."""
from __future__ import annotations

import calendar
import json
from datetime import date, timedelta
from io import BytesIO
from pathlib import Path
import sys

import openpyxl
import pandas as pd
import streamlit as st

from analytics import (_column_type, _find_header, compare_plan, identify_product, normalize,
                       parse_plan_workbook, parse_sales_workbook)
from excel_export import export_report
from report_store import default_db_path, list_reports, load_report, save_report
import ui

SALES_COLUMNS = ["Сотрудник исходный", "Сотрудник", "Сотрудник ключ", "Дата", "Продукт", "Баллы KPI", "Файл источника"]
ROMAN = {1: "I", 2: "II", 3: "III", 4: "IV"}
WEEK = "Неделя"
PAGES = ["Команда", "Сотрудник", "Расшифровка баллов", "Проверка файлов", "Архив отчётов"]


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


def business_days(start: date, end: date) -> int:
    """Рабочие дни с start по end включительно: без выходных и праздников из config.json."""
    if end < start:
        return 0
    return len(pd.bdate_range(start, end, freq="C", holidays=holidays))


def workdays(start: date, end: date) -> float:
    """Рабочие дни недели, но не больше недельной нормы из config.json."""
    return min(float(cfg.get("weekly_workdays", 5)), float(business_days(start, end)))


def passed_share(start: date, end: date) -> float:
    """Доля рабочих дней периода, прошедших к концу сегодняшнего дня."""
    if today < start:
        return 0.0
    if today >= end:
        return 1.0
    total = business_days(start, end)
    return business_days(start, today) / total if total else 1.0


def product_name(key: str) -> str:
    return cfg.get("product_names", {}).get(key, key)


def norm_text(key: str) -> str:
    points = float(cfg.get("points", {}).get(key, 0))
    return ui.num(points) if points else '0 <small>не утверждён</small>'


def person_cell(key: str) -> str:
    name, unit = people[key]
    return ui.esc(name) + (f'<small class="tag">{ui.esc(unit)}</small>' if unit else "")


def show_chart(chart, stretch: bool = True) -> None:
    """Графики без темы Streamlit: цвета и шрифты задаёт ui.py."""
    try:
        st.altair_chart(chart, width="stretch" if stretch else "content", theme=None)
    except TypeError:  # Streamlit старше 1.45
        st.altair_chart(chart, use_container_width=stretch, theme=None)


def timeline_rows(part: pd.DataFrame, period_plan: float | None, start: date, end: date) -> list[dict]:
    """Накопленный факт и план по неделям периода (для недели — по дням).

    План периода раскладывается по рабочим дням; факт после сегодняшнего дня не рисуется.
    """
    if (end - start).days <= 6:
        buckets = [(start + timedelta(days=i),) * 2 for i in range((end - start).days + 1)]
    else:
        buckets, monday = [], start - timedelta(days=start.weekday())
        while monday <= end:
            buckets.append((max(monday, start), min(monday + timedelta(days=6), end)))
            monday += timedelta(days=7)
    total_days = business_days(start, end) or 1
    rows, fact, plan_sum = [], 0.0, 0.0
    for first, last in buckets:
        fact += float(part.loc[part["Дата"].dt.date.between(first, last), "Баллы KPI"].sum())
        if period_plan is not None:
            plan_sum += period_plan * business_days(first, last) / total_days
        rows.append({"label": f"{last:%d.%m}", "fact": fact if first <= today else None,
                     "plan": plan_sum if period_plan is not None else None})
    return rows


def opens_as_excel(content: bytes) -> bool:
    """Проверка до разбора: книга .xlsx должна открываться, иначе файл повреждён или это не Excel."""
    try:
        openpyxl.load_workbook(BytesIO(content), read_only=True).close()
        return True
    except Exception:
        return False


def skipped_rows(content: bytes) -> dict[str, dict] | None:
    """Делит строки, которые analytics.py пропустил, на служебные и настоящие ошибки.

    Отбор строк повторяет parse_sales_workbook. Служебная строка — без даты, суммы
    и номера договора: например, справочник видов кредита или список ФИО под данными.
    """
    try:
        sheets = pd.read_excel(BytesIO(content), sheet_name=None, header=None, engine="openpyxl")
    except Exception:
        return None
    result: dict[str, dict] = {}
    for sheet_name, raw in sheets.items():
        found = _find_header(raw)
        if not found:
            continue
        header_row, header_values = found
        names, used = [], {}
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
        skip = set(employee_cols + date_cols) | {c for c in data.columns if "подразделение" in normalize(c)}
        payload_cols = [c for c in data.columns if c not in skip] or [
            c for c in data.columns if c not in set(employee_cols + date_cols)]
        has_payload = data[payload_cols].notna().any(axis=1)
        has_employee = data[employee_col].notna() & data[employee_col].astype(str).str.strip().ne("")
        parsed = {col: pd.to_datetime(data[col], errors="coerce", dayfirst=True, format="mixed") for col in date_cols}
        rows = has_payload & has_employee
        date_col = max(date_cols, key=lambda col: int(parsed[col][rows].notna().sum()))
        evidence_cols = date_cols + [
            c for c in names if any(t in normalize(c) for t in ("сумма", "премия", "остаток"))
            or ("договор" in normalize(c) and "номер" in normalize(c))]
        filled = data[evidence_cols].notna() & data[evidence_cols].astype(str).apply(lambda s: s.str.strip().ne(""))
        evidence = filled.any(axis=1)
        no_employee = has_payload & ~has_employee
        bad_date = rows & parsed[date_col].isna()
        result[str(sheet_name)] = {
            "no_employee": {"service": int((no_employee & ~evidence).sum()), "real": int((no_employee & evidence).sum())},
            "bad_date": {"service": int((bad_date & ~evidence).sum()), "real": int((bad_date & evidence).sum())}}
    return result


def products_of(part: pd.DataFrame) -> list[tuple[str, float, int]]:
    """(ключ продукта, баллы, продаж) в порядке убывания баллов."""
    grouped = part.groupby("Продукт")["Баллы KPI"].agg(["sum", "size"]).sort_values(["sum", "size"], ascending=False)
    return [(key, float(row["sum"]), int(row["size"])) for key, row in grouped.iterrows()]


def open_saved_report(report_id: int) -> None:
    st.session_state["report_source_id"] = int(report_id)
    st.session_state["page"] = "Команда"


st.set_page_config(page_title="KPI продаж", layout="wide", initial_sidebar_state="expanded")
st.markdown(ui.CSS, unsafe_allow_html=True)

try:
    base_config = load_config()
    all_reports = list_reports(default_db_path())
except Exception as exc:
    st.error(f"Не удалось прочитать настройки или локальный архив отчётов ({type(exc).__name__}).")
    st.stop()

report_map = {int(item["id"]): item for item in all_reports}
report_options: list[int | None] = [None, *report_map]
with st.sidebar:
    # Config/date headers use the selected saved snapshot when a historical report is open.
    st.html(ui.brand("KPI продаж", "Архив отчётов" if all_reports else "Отчёты на этом компьютере"))
    source_id = st.selectbox(
        "Источник данных", report_options,
        format_func=lambda value: "Новые Excel-файлы" if value is None else
        f"{report_map[value]['saved_at'][:10]} · {report_map[value]['title']}",
        key="report_source_id",
    )
    if source_id is None:
        st.html(ui.side_label("Файлы"))
        uploads = st.file_uploader(
            "Выгрузки по продуктам и квартальный план", type=["xlsx"], accept_multiple_files=True,
            help="Выделите Excel-книги сразу. Продукт определяется по имени файла, план — по содержимому.")
    else:
        uploads = None
        st.caption("Открыт сохранённый снимок. Исходные Excel-книги не требуются.")
    nav_slot = st.container()
    filter_slot = st.container()
    st.html(ui.side_foot("Отчёты хранятся локально. Исходные Excel-книги и данные клиентов в архив не сохраняются."))

saved_snapshot = None
if source_id is not None:
    try:
        saved_snapshot = load_report(int(source_id), default_db_path())
        cfg = saved_snapshot["metadata"].get("config", base_config)
        today = date.fromisoformat(saved_snapshot["metadata"].get("as_of", date.today().isoformat()))
        sales = saved_snapshot["sales"]
        plan = saved_snapshot["plan"]
        plan_calendar = saved_snapshot["metadata"].get("plan_calendar", {})
        quarter_days = float(saved_snapshot["metadata"].get("quarter_days", cfg.get("plan_workdays", 64)))
        # Снимки до появления серых строк хранят пары (файл, текст): считаем их замечаниями.
        issues = [(*item, "error")[:3] for item in saved_snapshot["metadata"].get("issues", [])]
        file_rows = []
        for item in saved_snapshot["metadata"].get("files", []):
            frame = sales[sales["Файл источника"] == item["name"]].copy()
            file_rows.append({"name": item["name"], "product": item.get("product"), "frame": frame,
                              "broken": bool(item.get("broken"))})
        plan_file_name = saved_snapshot["metadata"].get("plan_file_name")
    except Exception as exc:
        st.error(f"Не удалось открыть сохранённый отчёт ({type(exc).__name__}).")
        st.stop()
else:
    cfg = base_config
    today = date.today()
    frames: list[pd.DataFrame] = []
    file_rows: list[dict] = []
    # (файл, текст, вид): "error" — замечание, "info" — серая справка, в счётчик замечаний не входит.
    issues: list[tuple[str, str, str]] = []
    seen: set[bytes] = set()
    plan_file = None
    plan_file_name = None
    NO_EMPLOYEE, BAD_DATE = "строк с данными, но без сотрудника", "строк с продавцом, но неверной/пустой датой"

    for upload in uploads or []:
        content = upload.getvalue()
        if content in seen:
            issues.append((upload.name, "Этот файл уже загружен, повтор не учитывается.", "error"))
            continue
        seen.add(content)
        if not opens_as_excel(content):
            issues.append((upload.name, "Файл повреждён или это не Excel-книга.", "error"))
            file_rows.append({"name": upload.name, "product": None, "frame": pd.DataFrame(), "broken": True})
            continue
        product = identify_product(upload.name, cfg)
        # План лежит в том же списке, что и выгрузки: узнаём его по содержимому книги.
        if product is None and not parse_plan_workbook(content, cfg)[0].empty:
            if plan_file is None:
                plan_file = upload
            else:
                issues.append((upload.name, f"Загружено несколько планов, используется «{plan_file.name}».", "error"))
            continue
        frame, found = parse_sales_workbook(upload.name, content, cfg)
        skipped = skipped_rows(content) if any(NO_EMPLOYEE in t or BAD_DATE in t for t in found) else None
        service = 0
        for text in found:
            message = text.removeprefix(upload.name).lstrip(" /:")
            message = message[:1].upper() + message[1:]
            sheet = message.split(":", 1)[0]
            # Пропущенные строки без даты, суммы и номера договора — справочные хвосты выгрузки, а не ошибки.
            for marker, kind in ((NO_EMPLOYEE, "no_employee"), (BAD_DATE, "bad_date")):
                if marker in message and skipped and sheet in skipped:
                    service += skipped[sheet][kind]["service"]
                    real = skipped[sheet][kind]["real"]
                    message = message.rsplit(":", 1)[0] + f": {real}." if real else ""
            if message:
                issues.append((upload.name, message, "error"))
        if service:
            issues.append((upload.name, f"Служебные строки пропущены: {service}.", "info"))
        if not frame.empty:
            frames.append(frame)
        file_rows.append({"name": upload.name, "product": product, "frame": frame, "broken": False})

    sales = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=SALES_COLUMNS)
    plan = pd.DataFrame()
    plan_calendar: dict = {}
    if plan_file:
        plan_file_name = plan_file.name
        plan, plan_issues, plan_calendar = parse_plan_workbook(plan_file.getvalue(), cfg)
        issues.extend((plan_file.name, text.removeprefix("План: "), "error") for text in plan_issues)

    quarter_days = float(plan_calendar.get("quarter_days") or cfg.get("plan_workdays", 64))
errors = [item for item in issues if item[2] == "error"]

try:
    quarter_start = date.fromisoformat(cfg.get("quarter_start", f"{today.year}-01-01"))
    quarter_end = date.fromisoformat(cfg.get("quarter_end", today.isoformat()))
    threshold = float(cfg.get("threshold_percent", 100))
    # Снимок, сохранённый до появления этих настроек, берёт их из текущего config.json.
    holidays = [date.fromisoformat(day) for day in cfg.get("holidays", base_config.get("holidays", []))]
    # План меньше этого числа баллов — заглушка (например, 0,1 у вакансии), а не настоящий план.
    min_plan = float(cfg.get("min_plan_points", base_config.get("min_plan_points", 1)))
except Exception:
    st.error("Не удалось прочитать даты, порог или праздники в config.json.")
    st.stop()

quarter_name = f"{ROMAN[(quarter_start.month - 1) // 3 + 1]} квартал {quarter_start.year}"


def issues_table() -> str:
    """Ошибки — обычными строками; пропущенные служебные строки — серыми, это не ошибка."""
    if not issues:
        return ui.note("Замечаний к файлам нет.")
    rows = [[ui.esc(name), ui.esc(text)] if kind == "error"
            else [f'<span class="mute">{ui.esc(name)}</span>', f'<span class="mute">{ui.esc(text)}</span>']
            for name, text, kind in sorted(issues, key=lambda item: item[2] != "error")]
    table = ui.table([("Файл", "name"), ("Замечание", "")], rows, dense=True)
    if errors:
        return table
    return ui.note("Ошибок в файлах нет.") + '<div style="height:12px"></div>' + table


def render_archive() -> None:
    st.html(ui.page("Локальная история", "Архив отчётов",
                    "Снимки обработанных данных на этом компьютере"))
    st.caption(f"База архива: {default_db_path()}")
    if not all_reports:
        st.info("Сохранённых отчётов пока нет. Загрузите обезличенные Excel-файлы, откройте раздел «Команда» и сохраните отчёт.")
        return
    st.write("Отчёты сохраняются отдельно от исходных Excel-книг. Они останутся доступны после перезапуска приложения.")
    for item in all_reports:
        label = f"{item['saved_at'][:10]} · {item['title']}"
        with st.expander(label):
            st.write(f"Период: {item['period']} ({item['period_start']} — {item['period_end']})")
            st.write(f"Продаж: {item['sales_count']} · сотрудников: {item['employee_count']} · файлов: {item['file_count']}")
            st.button(
                "Открыть отчёт",
                key=f"open_report_{item['id']}",
                on_click=open_saved_report,
                args=(item["id"],),
            )


# Раздел навигации доступен и без загруженных файлов, чтобы можно было открыть архив.
page_name = nav_slot.radio("Раздел", PAGES, key="page", label_visibility="collapsed")
if page_name == "Архив отчётов" and sales.empty:
    render_archive()
    st.stop()


# ---------------------------------------------------------------- Пустой экран
if sales.empty:
    st.html(ui.page(quarter_name, "Отчёт по KPI продаж"))
    if not plan.empty:
        st.html(ui.notice(f"План прочитан: {ui.plural(len(plan), 'сотрудник', 'сотрудника', 'сотрудников')}. "
                          "Теперь добавьте выгрузки по продуктам, чтобы появился отчёт."))
    if errors:
        st.html(ui.card(ui.heading("Продаж в загруженных файлах не найдено"), issues_table()))
    st.html(ui.card(
        ui.heading("С чего начать"),
        ui.note("Нажмите зелёную кнопку «Upload» (загрузить) на панели слева и выделите все книги сразу "
                "или перетащите их мышкой в рамку вокруг кнопки. Нужны выгрузки по продуктам "
                "и квартальный план. Программа сама определит, где что. Недостающие файлы можно добавить позже."),
        '<div style="height:16px"></div>',
        ui.table(
            [("Продукт", ""), ("В имени файла должно быть", ""), ("Баллов за продажу", "n")],
            [[ui.esc(product_name(key)),
              ui.esc(" или ".join(f"«{term}»" for term in cfg.get("product_keywords", {}).get(key, []))),
              norm_text(key)] for key in cfg.get("points", {})]),
        '<div style="height:12px"></div>',
        ui.note("Имя книги с квартальным планом может быть любым. "
                "Баллы и названия продуктов меняются в config.json рядом с программой.")))
    st.stop()

# ---------------------------------------------------------------- Разделы и фильтры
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
saved_metadata = saved_snapshot["metadata"] if saved_snapshot else {}
saved_period = saved_metadata.get("period_choice", quarter_name)
period_index = period_options.index(saved_period) if saved_period in period_options else 0
source_suffix = str(source_id) if source_id is not None else "new"

# Неделя открывается на последних продажах квартала, а не на пустом периоде.
sale_days = sales["Дата"].dt.date
sale_days = sale_days[sale_days.between(quarter_start, quarter_end)]
base_day = sale_days.max() if not sale_days.empty else min(max(today, quarter_start), quarter_end)

start_date, end_date, period_days = quarter_start, quarter_end, quarter_days
period_kind = "Квартал"
with filter_slot:
    st.html(ui.side_label("Фильтры"))
    period_choice = st.selectbox("Период", period_options, index=period_index, key=f"period_{source_suffix}")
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
        week_default = (monday, monday + timedelta(days=6))
        if saved_snapshot and saved_period == WEEK:
            try:
                week_default = (
                    date.fromisoformat(saved_metadata["start_date"]),
                    date.fromisoformat(saved_metadata["end_date"]),
                )
            except (KeyError, TypeError, ValueError):
                pass
        picked = st.date_input(
            "Даты недели", value=week_default, format="DD.MM.YYYY", key=f"week_{source_suffix}"
        )
        picked = picked if isinstance(picked, (tuple, list)) else (picked,)
        if not picked:
            st.stop()
        # Пока выбрана только первая дата, диапазон состоит из одного дня.
        start_date, end_date = min(picked), max(picked)
        if (end_date - start_date).days > 6:
            end_date = start_date + timedelta(days=6)
        period_days = workdays(start_date, end_date)
    employee_defaults = [key for key in saved_metadata.get("selected_keys", []) if key in people_order]
    selected = st.multiselect(
        "Сотрудники", people_order, default=employee_defaults, placeholder="Все сотрудники",
        format_func=lambda key: people[key][0], key=f"employees_{source_suffix}"
    )
selected_keys = set(selected or people_order)

# ---------------------------------------------------------------- Расчёт за период
staff_sales = sales[sales["Сотрудник ключ"].isin(selected_keys)]
view = staff_sales[staff_sales["Дата"].dt.date.between(start_date, end_date)]

# План на сегодня — часть плана периода по прошедшим рабочим дням. Считает тот же compare_plan.
days_now = period_days * passed_share(start_date, end_date)
comparison = pd.DataFrame()
period_targets: dict[str, float] = {}
if not plan.empty:
    full = compare_plan(view, plan, cfg, period_days, quarter_days)
    period_targets = dict(zip(full["Сотрудник ключ"], full["План периода баллы"].astype(float)))
    comparison = compare_plan(view, plan, cfg, days_now, quarter_days)
    comparison = comparison[comparison["Сотрудник ключ"].isin(selected_keys)]
has_plan = not comparison.empty

people_rows: list[dict] = []
stub_plans: set[str] = set()
for _, row in comparison.iterrows():
    target = float(row["План периода баллы"])
    if float(row["План квартал баллы"]) < min_plan:
        # План меньше min_plan_points (например 0,1) — заглушка в книге плана: считаем «нет плана».
        stub_plans.add(row["Сотрудник ключ"])
        people_rows.append({"key": row["Сотрудник ключ"], "fact": float(row["Факт баллы"]), "plan": None,
                            "sales": int(row["Продаж"]), "period_plan": None, "quarter": None,
                            "completion": None, "delta": None, "stub": True})
        continue
    people_rows.append({
        "key": row["Сотрудник ключ"], "fact": float(row["Факт баллы"]), "plan": target, "sales": int(row["Продаж"]),
        "period_plan": period_targets.get(row["Сотрудник ключ"], 0.0),
        "quarter": float(row["План квартал баллы"]),
        "completion": float(row["Выполнение %"]) if target > 0 else None,
        "delta": float(row["Отклонение баллы"]) if target > 0 else None})
# Те, у кого есть продажи, но нет строки в плане, тоже должны быть видны.
planned = {row["key"] for row in people_rows}
real_plan = comparison[~comparison["Сотрудник ключ"].isin(stub_plans)] if has_plan else comparison
for key, group in view[~view["Сотрудник ключ"].isin(planned)].groupby("Сотрудник ключ"):
    people_rows.append({"key": key, "fact": float(group["Баллы KPI"].sum()), "plan": None, "sales": len(group),
                        "period_plan": None, "quarter": None, "completion": None, "delta": None})
# Сначала отстающие; без плана — в конце.
people_rows.sort(key=lambda r: (r["completion"] is None, r["completion"] or 0, people[r["key"]][0]))

total_fact = float(view["Баллы KPI"].sum())
total_plan = float(real_plan["План периода баллы"].sum()) if has_plan else 0.0
total_period_plan = sum(r["period_plan"] or 0.0 for r in people_rows)
team_completion = total_fact / total_plan * 100 if total_plan > 0 else None
period_label = f"{start_date:%d.%m} – {end_date:%d.%m.%Y}"
period_title = quarter_name if period_kind == "Квартал" else period_choice if period_kind == "Месяц" else f"Неделя {short_range(start_date, end_date)}"
eyebrow = f"{period_title} · {period_label} · данные на {min(max(today, start_date), end_date):%d.%m.%Y}"
step_name = "по дням" if (end_date - start_date).days <= 6 else "по неделям"


def issues_notice() -> None:
    # Служебные строки (серые в «Проверке файлов») в счётчик не входят.
    if errors:
        st.html(ui.notice(f"{ui.plural(len(errors), 'замечание', 'замечания', 'замечаний')} к загруженным файлам — "
                          "см. раздел «Проверка файлов»."))


if page_name in ("Команда", "Сотрудник", "Расшифровка баллов", "Архив отчётов"):
    workbook = export_report(
        title=saved_snapshot["title"] if saved_snapshot else period_title,
        period=period_label, as_of=today, people_rows=people_rows, people=people,
        view=view, plan=plan[plan["Сотрудник ключ"].isin(selected_keys)] if not plan.empty else plan,
        products=[(product_name(key), points, count) for key, points, count in products_of(view)],
        timeline=timeline_rows(view, total_period_plan if has_plan else None, start_date, end_date),
        issues=issues, total_fact=total_fact, total_plan=total_plan, period_plan=total_period_plan,
    )
    st.download_button(
        "Скачать отчёт в Excel", workbook, file_name=f"KPI_{start_date}_{end_date}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        help="Сводка, диаграммы и данные за выбранный период и сотрудников.",
    )

if not saved_snapshot:
    with st.expander("Сохранить текущий отчёт в архив"):
        st.caption("Сохранится обработанная сводка и настройки расчёта. Исходные Excel-книги и клиентские поля не сохраняются.")
        with st.form("save_report_form"):
            report_title = st.text_input(
                "Название отчёта", value=f"{period_title} · {period_label}", key="new_report_title"
            )
            save_clicked = st.form_submit_button("Сохранить отчёт")
        if save_clicked:
            report_metadata = {
                "as_of": today.isoformat(),
                "period_choice": period_choice,
                "period_title": period_title,
                "period_label": period_label,
                "start_date": start_date.isoformat(),
                "end_date": end_date.isoformat(),
                "period_days": float(period_days),
                "selected_keys": sorted(selected_keys),
                "quarter_start": quarter_start.isoformat(),
                "quarter_end": quarter_end.isoformat(),
                "quarter_days": float(quarter_days),
                "plan_calendar": plan_calendar,
                "config": cfg,
                "issues": [list(item) for item in issues],
                "files": [{"name": item["name"], "product": item["product"], "broken": bool(item.get("broken"))}
                          for item in file_rows],
                "plan_file_name": plan_file_name,
            }
            try:
                saved_id = save_report(report_title, report_metadata, sales, plan, default_db_path())
                st.success(f"Отчёт сохранён в локальный архив (№ {saved_id}).")
            except Exception as exc:
                st.error(f"Не удалось сохранить отчёт ({type(exc).__name__}).")


# ---------------------------------------------------------------- Команда
if page_name == "Команда":
    st.html(ui.page(eyebrow, "Команда",
                    f"{ui.plural(len(people_rows), 'сотрудник', 'сотрудника', 'сотрудников')} · "
                    f"{ui.plural(len(view), 'продажа', 'продажи', 'продаж')}"))
    issues_notice()

    recent = view[view["Дата"].dt.date.between(today - timedelta(days=6), today)]["Баллы KPI"].sum()
    rated = [r for r in people_rows if r["completion"] is not None]
    behind = [r for r in rated if r["completion"] < threshold]
    near = [r for r in behind if ui.tone(r["completion"], threshold) == "near"]
    cards = [ui.kpi("Факт", f"{ui.num(total_fact)}<small>баллов</small>",
                    f"{ui.num(recent, True)} за последние 7 дней")]
    if has_plan:
        css = ui.tone(team_completion, threshold)
        cards += [
            ui.kpi("План на сегодня", f"{ui.num(total_plan)}<small>баллов</small>",
                   f"из {ui.num(total_period_plan)} на весь период"),
            ui.kpi("Выполнение", ui.percent(team_completion) if team_completion is not None else "–",
                   f'<span class="{css}">{ui.num(total_fact - total_plan, True)}</span> баллов к плану на сегодня', css),
            ui.kpi("Отстают от плана", f"{len(behind)}<small>из {len(rated)}</small>",
                   f"{len(near)} близко к плану, {len(rated) - len(behind)} выполнили",
                   "bad" if len(behind) > len(rated) / 2 else "")]
    else:
        cards += [ui.kpi("План на сегодня", "–", "загрузите книгу квартального плана"),
                  ui.kpi("Выполнение", "–", "нет плана для сравнения"),
                  ui.kpi("Отстают от плана", "–", "нет плана для сравнения")]
    st.html(ui.kpis(*cards))

    left, right = st.columns([1.7, 1], gap="medium")
    with left.container(key="card_staff"):
        st.html(ui.heading("Выполнение плана по сотрудникам", "сначала отстающие")
                + ui.legend(ui.STATUS_LEGEND if has_plan else []))
        if people_rows:
            show_chart(ui.staff_chart([{
                "name": people[r["key"]][0], "fact": r["fact"], "plan": r["plan"] if r["completion"] is not None else None,
                "tone": ui.tone(r["completion"], threshold),
                "label": ui.percent(r["completion"]) if r["completion"] is not None else "нет плана"}
                for r in people_rows]))
        else:
            st.html(ui.note("За выбранный период продаж не найдено."))
    with right.container(key="card_products"):
        st.html(ui.heading("Баллы по продуктам", period_title))
        items = products_of(view)
        scored = [(ui.PRODUCT_PALETTE[i % len(ui.PRODUCT_PALETTE)], product_name(k), p, n)
                  for i, (k, p, n) in enumerate(x for x in items if x[1] > 0)]
        if scored:
            show_chart(ui.donut(scored, total_fact), stretch=False)
            st.html(ui.share_list(scored, total_fact))
        else:
            st.html(ui.note("Баллов за период нет."))
        unscored = [f"{product_name(k)} ({n})" for k, p, n in items if p == 0]
        if unscored:
            st.html(ui.note("Без утверждённого норматива, 0 баллов: " + ", ".join(unscored) + " продаж."))

    with st.container(key="card_weeks"):
        st.html(ui.heading(f"Накопленные баллы команды {step_name}", period_label)
                + ui.legend([("line", ui.ACCENT, "Факт"), ("dash", ui.PLAN_LINE, "План")] if has_plan
                            else [("line", ui.ACCENT, "Факт")]))
        show_chart(ui.timeline_chart(timeline_rows(view, total_period_plan if has_plan else None, start_date, end_date)))

    with st.container(key="card_table"):
        st.html(ui.heading("Сотрудники", "сначала отстающие"))
        rows = []
        for r in people_rows:
            rows.append([person_cell(r["key"]), ui.num(r["fact"]),
                         ui.num(r["plan"]) if r["plan"] is not None else "–",
                         f'<span class="{ui.tone(r["completion"], threshold)}">{ui.percent(r["completion"])}</span>'
                         if r["completion"] is not None else "–",
                         ui.num(r["delta"], True) if r["delta"] is not None else "–",
                         str(r["sales"]), ui.status(r["completion"], threshold)])
        st.html(ui.table([("Сотрудник", "name"), ("Факт", "n"), ("План на сегодня", "n"), ("Выполнение", "n"),
                          ("Отклонение", "n"), ("Продаж", "n"), ("Статус", "")], rows))

# ---------------------------------------------------------------- Сотрудник
elif page_name == "Сотрудник":
    available = [key for key in people_order if key in selected_keys]
    with_sales = set(view["Сотрудник ключ"])
    default = next((i for i, key in enumerate(available) if key in with_sales), 0)
    header = st.empty()
    pick, _ = st.columns([1, 2])
    person = pick.selectbox("Сотрудник", available, index=default, format_func=lambda key: people[key][0])
    name, unit = people[person]
    header.html(ui.page(eyebrow, name, f"Подразделение {ui.esc(unit)}" if unit else ""))
    issues_notice()

    mine = view[view["Сотрудник ключ"] == person]
    record = next((r for r in people_rows if r["key"] == person), None) or {
        "fact": 0.0, "plan": None, "completion": None, "delta": None, "quarter": None, "period_plan": None, "sales": 0}
    facts = [("Факт, баллов", ui.num(record["fact"])),
             ("План на сегодня, баллов", ui.num(record["plan"]) if record["plan"] is not None else "–"),
             ("Отклонение, баллов", ui.num(record["delta"], True) if record["delta"] is not None else "–"),
             ("Продаж", str(len(mine)))]
    no_plan = (f"План в книге меньше {ui.num(min_plan)} балла — это заглушка, процент выполнения не считается."
               if record.get("stub") else "Сотрудника нет в книге плана: процент выполнения не считается.")
    st.html(ui.hero(record["completion"], threshold, record["fact"], record["plan"], record["period_plan"], facts, no_plan))

    left, right = st.columns([1.3, 1], gap="medium")
    with left.container(key="card_person_weeks"):
        st.html(ui.heading(f"Накопленные баллы {step_name}", period_label)
                + ui.legend([("line", ui.ACCENT, "Факт"), ("dash", ui.PLAN_LINE, "План")] if record["period_plan"]
                            else [("line", ui.ACCENT, "Факт")]))
        show_chart(ui.timeline_chart(timeline_rows(mine, record["period_plan"], start_date, end_date)))
    with right.container(key="card_person_products"):
        st.html(ui.heading("Баллы по продуктам", period_title))
        if mine.empty:
            st.html(ui.note("За выбранный период продаж нет."))
        else:
            show_chart(ui.product_bars([(product_name(k), p, n) for k, p, n in products_of(mine)]))

    with st.container(key="card_person_sales"):
        st.html(ui.heading("Продажи", ui.plural(len(mine), "запись", "записи", "записей")))
        if mine.empty:
            st.html(ui.note("За выбранный период у сотрудника нет продаж."))
        else:
            st.html(ui.table(
                [("Дата", ""), ("Продукт", ""), ("Баллы", "n"), ("Файл", "")],
                [[f"{row['Дата']:%d.%m.%Y}", ui.esc(product_name(row["Продукт"])),
                  ui.num(row["Баллы KPI"]) if row["Баллы KPI"] else '<span class="zero">0</span>',
                  f"<small>{ui.esc(row['Файл источника'])}</small>"]
                 for _, row in mine.sort_values("Дата", ascending=False).iterrows()], dense=True))

# ---------------------------------------------------------------- Расшифровка
elif page_name == "Расшифровка баллов":
    st.html(ui.page(eyebrow, "Расшифровка баллов", "по сотрудникам и продуктам"))
    issues_notice()
    if view.empty:
        st.html(ui.card(ui.note("За выбранный период продаж не найдено.")))
    else:
        products = [key for key in cfg.get("points", {}) if key in set(view["Продукт"])]
        grouped = view.groupby(["Сотрудник ключ", "Продукт"])["Баллы KPI"].agg(["size", "sum"])

        def cell(count: int, points: float) -> str:
            return f"{ui.num(points)} <small>· {int(count)}</small>"

        rows = []
        for key in (k for k in people_order if k in set(view["Сотрудник ключ"])):
            cells = [person_cell(key)]
            for product in products:
                cells.append(cell(*grouped.loc[(key, product)]) if (key, product) in grouped.index
                             else '<span class="zero">–</span>')
            own = view[view["Сотрудник ключ"] == key]
            rows.append(cells + [cell(len(own), own["Баллы KPI"].sum())])
        totals = [view[view["Продукт"] == product] for product in products]
        st.html(ui.card(
            ui.table(
                [("Сотрудник", "name")]
                + [(f"{ui.esc(product_name(p))}<small>× {ui.num(cfg['points'][p])} за продажу</small>", "n") for p in products]
                + [("Всего", "n")],
                rows,
                ["Всего"] + [cell(len(t), t["Баллы KPI"].sum()) for t in totals] + [cell(len(view), total_fact)],
                dense=True),
            '<div style="height:12px"></div>',
            ui.note("В ячейке: баллы · число продаж. Под названием продукта — сколько баллов даёт одна продажа.")))
        zero = [product_name(p) for p in products if not float(cfg["points"][p])]
        if zero:
            st.html(ui.notice(f"Норматив пока не утверждён, баллы не начисляются: {', '.join(zero)}. "
                              "Задать его можно в config.json."))

# ---------------------------------------------------------------- Архив отчётов
elif page_name == "Архив отчётов":
    render_archive()

# ---------------------------------------------------------------- Проверка файлов
else:
    st.html(ui.page(eyebrow, "Проверка файлов",
                    ui.plural(len(file_rows) + (1 if plan_file_name else 0), "файл", "файла", "файлов")))
    loaded: dict[str, int] = {}
    for item in file_rows:
        if item["product"]:
            loaded[item["product"]] = loaded.get(item["product"], 0) + len(item["frame"])
    status_rows = [[ui.esc(product_name(key)),
                    ui.plural(loaded[key], "продажа", "продажи", "продаж") if key in loaded else '<span class="mute">не загружен</span>',
                    norm_text(key)] for key in cfg.get("points", {})]
    status_rows.append(["Квартальный план",
                        ui.plural(len(plan), "сотрудник", "сотрудника", "сотрудников") if not plan.empty
                        else '<span class="mute">не загружен</span>', ""])
    st.html(ui.card(ui.heading("Что загружено"),
                    ui.table([("Данные", ""), ("Принято", ""), ("Баллов за продажу", "n")], status_rows, dense=True)))

    rows, outside_total = [], 0
    for item in file_rows:
        frame = item["frame"]
        dates, outside = "–", 0
        if not frame.empty:
            days = frame["Дата"].dt.date
            dates = f"{days.min():%d.%m.%Y} – {days.max():%d.%m.%Y}" if days.min() != days.max() else f"{days.min():%d.%m.%Y}"
            outside = int((~days.between(quarter_start, quarter_end)).sum())
        outside_total += outside
        kind = ("повреждён" if item.get("broken") else
                ui.esc(product_name(item["product"])) if item["product"] else "не определён")
        rows.append([ui.esc(item["name"]), kind,
                     str(len(frame)), dates, f'<span class="bad">{outside}</span>' if outside else "0"])
    st.html(ui.card(ui.heading("Выгрузки"), ui.table(
        [("Файл", "name"), ("Продукт", ""), ("Строк принято", "n"), ("Даты продаж", ""), ("Вне квартала", "n")],
        rows, dense=True)))
    if outside_total:
        st.html(ui.notice(
            f"Вне квартала {quarter_start:%d.%m.%Y} – {quarter_end:%d.%m.%Y}: "
            f"{ui.plural(outside_total, 'продажа', 'продажи', 'продаж')}. В квартальный итог они не входят."))
    st.html(ui.card(ui.heading("Замечания"), issues_table()))
