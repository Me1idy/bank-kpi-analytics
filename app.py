from __future__ import annotations

import calendar
import json
from datetime import date, timedelta
from pathlib import Path
import sys

import pandas as pd
import streamlit as st

from analytics import compare_plan, normalize_employee, parse_plan_workbook, parse_sales_workbook


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def load_config() -> dict:
    with (app_dir() / "config.json").open("r", encoding="utf-8") as file:
        return json.load(file)


def fmt_number(value: float) -> str:
    return f"{value:,.0f}".replace(",", " ")


st.set_page_config(page_title="Аналитика KPI", page_icon="📊", layout="wide")
st.markdown(
    """
    <style>
    .stApp { background: #f7f9fc; }
    [data-testid="stHeader"] { background: rgba(255,255,255,0); }
    .block-container { max-width: 1440px; padding-top: 1.65rem; padding-bottom: 3rem; }
    h1, h2, h3 { color: #172b46; letter-spacing: -0.025em; }
    [data-testid="stMetric"] {
        background: #ffffff; border: 1px solid #e6ebf2; border-radius: 14px;
        padding: 1rem 1.1rem; box-shadow: 0 2px 8px rgba(20, 42, 70, .035);
    }
    [data-testid="stMetricLabel"] { color: #74839a; font-size: .82rem; }
    [data-testid="stMetricValue"] { color: #172b46; font-weight: 700; }
    [data-testid="stTabs"] [role="tab"] { font-weight: 650; }
    [data-testid="stDataFrame"] { border: 1px solid #e6ebf2; border-radius: 12px; overflow: hidden; }
    .page-kicker { color: #718198; font-size: .78rem; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; }
    .privacy-note { color: #63748a; font-size: .85rem; padding: .65rem .85rem; background: #eef6f2; border-radius: 10px; }
    </style>
    """,
    unsafe_allow_html=True,
)

try:
    cfg = load_config()
except Exception:
    st.error("Не удалось прочитать config.json рядом с программой. Проверьте файл настроек.")
    st.stop()

st.markdown('<div class="page-kicker">Локальная аналитика продаж</div>', unsafe_allow_html=True)
st.title("KPI сотрудников")
st.caption("План, факт и начисленные баллы по сотрудникам и продуктам.")

overview_tab, upload_tab = st.tabs(["Обзор", "Загрузка Excel"])

# Upload controls are placed in their own tab. Streamlit keeps UploadedFile objects
# in memory; no workbook is written to a path or cached by this app.
with upload_tab:
    st.subheader("Загрузите исходные файлы")
    st.markdown(
        '<div class="privacy-note">Файлы обрабатываются локально в памяти компьютера. '
        'Идентификаторы клиентов и договоров не попадают в таблицы дашборда.</div>',
        unsafe_allow_html=True,
    )
    upload_col, plan_col = st.columns([1.5, 1])
    with upload_col:
        uploads = st.file_uploader(
            "Выгрузки по продуктам",
            type=["xlsx"],
            accept_multiple_files=True,
            help="Выберите одну или несколько книг с продажами. Тип продукта определяется по имени файла.",
        )
    with plan_col:
        plan_upload = st.file_uploader(
            "Квартальный план",
            type=["xlsx"],
            accept_multiple_files=False,
            help="Книга плана сотрудников из папки проекта.",
        )
    if uploads:
        st.caption(f"Выбрано продуктовых файлов: {len(uploads)}")
    if plan_upload:
        st.caption("Квартальный план выбран")
    st.caption("Нормативы баллов редактируются в config.json рядом с программой.")

frames: list[pd.DataFrame] = []
issues: list[str] = []
for upload in uploads or []:
    frame, found_issues = parse_sales_workbook(upload.name, upload.getvalue(), cfg)
    issues.extend(found_issues)
    if not frame.empty:
        frames.append(frame)

sales = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(
    columns=["Сотрудник исходный", "Сотрудник", "Сотрудник ключ", "Дата", "Продукт", "Баллы KPI"]
)

plan = pd.DataFrame()
plan_calendar: dict = {}
if plan_upload:
    plan, plan_issues, plan_calendar = parse_plan_workbook(plan_upload.getvalue(), cfg)
    issues.extend(plan_issues)

if issues:
    with upload_tab:
        st.divider()
        st.subheader("Проверка файлов")
        for issue in issues:
            st.warning(issue)

with overview_tab:
    if sales.empty:
        st.info("Загрузите Excel-выгрузки во вкладке «Загрузка Excel», чтобы увидеть сводку по сотрудникам.")
        st.markdown("### Что будет на обзоре")
        preview_cols = st.columns(3)
        preview_cols[0].metric("Баллы за период", "—")
        preview_cols[1].metric("Выполнение плана", "—")
        preview_cols[2].metric("Сотрудники", "—")
    else:
        staff_names = set(sales["Сотрудник исходный"].dropna().unique())
        if not plan.empty:
            staff_names.update(plan["Сотрудник плана"].dropna().unique())
        staff_names = sorted(staff_names)

        filter_cols = st.columns([1.15, 1.15, 2.2])
        with filter_cols[0]:
            period_kind = st.selectbox("Период", ["Квартал", "Месяц", "Неделя"])
        with filter_cols[1]:
            if period_kind == "Месяц":
                month_names = cfg.get("plan_months", ["Октябрь", "Ноябрь", "Декабрь"])
                chosen_month = st.selectbox("Месяц", month_names)
            elif period_kind == "Неделя":
                today = date.today()
                monday = today - timedelta(days=today.weekday())
                selected_range = st.date_input(
                    "Даты недели", value=(monday, monday + timedelta(days=4)), format="DD.MM.YYYY"
                )
            else:
                st.selectbox("Месяц", ["Весь квартал"], disabled=True)
        with filter_cols[2]:
            selected_staff = st.multiselect("Сотрудники", staff_names, default=staff_names)

        quarter_start = date.fromisoformat(cfg.get("quarter_start", f"{date.today().year}-01-01"))
        quarter_end = date.fromisoformat(cfg.get("quarter_end", date.today().isoformat()))
        quarter_days = float(plan_calendar.get("quarter_days") or cfg.get("plan_workdays", 64))
        period_days = quarter_days
        if period_kind == "Квартал":
            start_date, end_date = quarter_start, quarter_end
        elif period_kind == "Месяц":
            month_number = cfg.get("plan_month_numbers", {}).get(chosen_month)
            if month_number is None:
                st.error("Для выбранного месяца укажите номер месяца в config.json.")
                st.stop()
            start_date = date(quarter_start.year, int(month_number), 1)
            end_date = date(
                quarter_start.year,
                int(month_number),
                calendar.monthrange(quarter_start.year, int(month_number))[1],
            )
            period_days = float(
                plan_calendar.get("month_days", {}).get(
                    chosen_month, cfg.get("plan_days_by_month", {}).get(chosen_month, 0)
                )
            )
        else:
            if isinstance(selected_range, tuple) and len(selected_range) == 2:
                start_date, end_date = selected_range
            else:
                start_date = end_date = selected_range
            if end_date < start_date:
                start_date, end_date = end_date, start_date
            if (end_date - start_date).days > 6:
                st.warning("Для недельного сравнения выберите диапазон не длиннее семи календарных дней.")
                end_date = start_date + timedelta(days=6)
            period_days = min(
                float(cfg.get("weekly_workdays", 5)),
                float(len(pd.bdate_range(start_date, end_date))),
            )

        selected_keys = {normalize_employee(name) for name in selected_staff}
        view = sales[sales["Сотрудник ключ"].isin(selected_keys)].copy()
        view = view[view["Дата"].dt.date.between(start_date, end_date)]

        comparison = pd.DataFrame()
        if not plan.empty:
            comparison = compare_plan(view, plan, cfg, period_days, quarter_days)
            comparison = comparison[comparison["Сотрудник ключ"].isin(selected_keys)].copy()

        total_fact = float(view["Баллы KPI"].sum())
        employee_count = int(view["Сотрудник ключ"].nunique())
        if not comparison.empty:
            total_plan = float(comparison["План периода баллы"].sum())
            team_completion = total_fact / total_plan * 100 if total_plan > 0 else 0.0
            staff_count = len(comparison)
        else:
            total_plan = 0.0
            team_completion = 0.0
            staff_count = employee_count

        metric_cols = st.columns(4)
        metric_cols[0].metric("Факт баллов", fmt_number(total_fact))
        metric_cols[1].metric("План на период", fmt_number(total_plan) if not comparison.empty else "Загрузите план")
        metric_cols[2].metric("Выполнение", f"{team_completion:.1f}%" if not comparison.empty else "—")
        metric_cols[3].metric("Сотрудники", str(staff_count))

        if not comparison.empty:
            st.progress(min(max(team_completion / 100, 0.0), 1.0))
            st.caption(f"Командное выполнение плана: {team_completion:.1f}%")
        st.divider()

        chart_col, progress_col = st.columns([1.55, 1])
        with chart_col:
            st.subheader("План и факт по сотрудникам")
            if not comparison.empty:
                employee_chart = comparison.set_index("Сотрудник плана")[["План периода баллы", "Факт баллы"]]
                st.bar_chart(employee_chart, height=max(340, min(620, len(employee_chart) * 34)))
            elif not view.empty:
                employee_chart = view.groupby("Сотрудник", as_index=True)["Баллы KPI"].sum().sort_values(ascending=False)
                st.bar_chart(employee_chart, height=max(340, min(620, len(employee_chart) * 34)))
            else:
                st.info("За выбранный период продаж не найдено.")

        with progress_col:
            st.subheader("Баллы по продуктам")
            product_summary = view.groupby("Продукт", as_index=False).agg(
                Баллы=("Баллы KPI", "sum"), Продаж=("Продукт", "size")
            )
            if not product_summary.empty:
                st.bar_chart(product_summary.set_index("Продукт")["Баллы"], height=340)
                st.dataframe(product_summary, use_container_width=True, hide_index=True)
            else:
                st.info("Нет данных по продуктам за выбранный период.")

        st.divider()
        st.subheader("Результаты сотрудников")
        if not comparison.empty:
            employee_table = comparison[[
                "Сотрудник плана", "План периода баллы", "Факт баллы", "Выполнение %", "Отклонение баллы", "Продаж"
            ]].sort_values("Выполнение %", ascending=False)
            st.dataframe(
                employee_table,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "План периода баллы": st.column_config.NumberColumn(format="%.0f"),
                    "Факт баллы": st.column_config.NumberColumn(format="%.0f"),
                    "Выполнение %": st.column_config.ProgressColumn(
                        format="%.1f%%", min_value=0, max_value=max(100.0, float(employee_table["Выполнение %"].max() or 0))
                    ),
                    "Отклонение баллы": st.column_config.NumberColumn(format="%+.0f"),
                },
            )
        else:
            employee_table = view.groupby("Сотрудник", as_index=False).agg(
                Баллы=("Баллы KPI", "sum"), Продаж=("Продукт", "size")
            ).sort_values("Баллы", ascending=False)
            st.dataframe(employee_table, use_container_width=True, hide_index=True)

        st.subheader("Начисление по продуктам и сотрудникам")
        detail = view.groupby(["Сотрудник", "Продукт"], as_index=False).agg(
            Продаж=("Продукт", "size"), Баллы=("Баллы KPI", "sum")
        ).sort_values(["Сотрудник", "Продукт"])
        st.dataframe(detail, use_container_width=True, hide_index=True)
