"""Create a local Excel workbook from the displayed KPI report."""
from io import BytesIO

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def export_report(*, title, period, as_of, people_rows, people, view, plan,
                  products, timeline, issues, total_fact, total_plan, period_plan):
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Сводка"

    def append(sheet, values):
        sheet.append(list(values))
        # Workbook data can contain user supplied names and filenames. Keep text as text.
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"

    for row in [("Отчёт", title), ("Период", period), ("Дата расчёта", str(as_of)),
                ("Факт, баллы", total_fact), ("План на сегодня, баллы", total_plan),
                ("План периода, баллы", period_plan),
                ("Выполнение, %", total_fact / total_plan * 100 if total_plan else None),
                ("Продаж", len(view))]:
        append(summary, row)

    staff = workbook.create_sheet("Сотрудники")
    append(staff, ["Сотрудник", "Подразделение", "Факт", "План на сегодня", "План периода",
                   "План квартала", "Выполнение, %", "Отклонение", "Продаж"])
    for row in people_rows:
        name, unit = people[row["key"]]
        append(staff, [name, unit, row["fact"], row["plan"], row["period_plan"], row["quarter"],
                       row["completion"], row["delta"], row["sales"]])
    if people_rows:
        chart = BarChart()
        chart.title = "Факт и план по сотрудникам"
        chart.y_axis.title = "Баллы"
        chart.add_data(Reference(staff, min_col=3, max_col=4, min_row=1, max_row=staff.max_row), titles_from_data=True)
        chart.set_categories(Reference(staff, min_col=1, min_row=2, max_row=staff.max_row))
        chart.width, chart.height = 24, 12
        staff.add_chart(chart, "K2")

    product_sheet = workbook.create_sheet("Продукты")
    append(product_sheet, ["Продукт", "Баллы", "Продаж"])
    for name, points, count in products:
        append(product_sheet, [name, points, count])
    breakdown = workbook.create_sheet("Расшифровка")
    append(breakdown, ["Сотрудник", "Продукт", "Баллы", "Продаж"])
    for (key, product), group in view.groupby(["Сотрудник ключ", "Продукт"]):
        append(breakdown, [people[key][0], product, float(group["Баллы KPI"].sum()), len(group)])

    trend = workbook.create_sheet("Динамика")
    append(trend, ["Дата", "Факт", "План"])
    for row in timeline:
        append(trend, [row["label"], row["fact"], row["plan"]])
    if timeline:
        line = LineChart()
        line.title = "Накопленные баллы"
        line.add_data(Reference(trend, min_col=2, max_col=3, min_row=1, max_row=trend.max_row), titles_from_data=True)
        line.set_categories(Reference(trend, min_col=1, min_row=2, max_row=trend.max_row))
        line.width, line.height = 20, 10
        trend.add_chart(line, "E2")

    sales = workbook.create_sheet("Продажи")
    append(sales, ["Сотрудник", "Дата", "Продукт", "Баллы KPI", "Файл источника"])
    for _, row in view.sort_values("Дата").iterrows():
        append(sales, [people[row["Сотрудник ключ"]][0], row["Дата"].date(), row["Продукт"],
                       row["Баллы KPI"], row["Файл источника"]])
    plan_sheet = workbook.create_sheet("Квартальный план")
    append(plan_sheet, ["Сотрудник", "План квартала, баллы"])
    if not plan.empty:
        for _, row in plan.iterrows():
            append(plan_sheet, [row["Сотрудник плана"], row["План квартал баллы"]])
    checks = workbook.create_sheet("Проверка файлов")
    append(checks, ["Файл", "Замечание", "Тип"])
    for issue in issues:
        append(checks, [issue[0], issue[1], issue[2] if len(issue) > 2 else "error"])

    for sheet in workbook:
        sheet.freeze_panes = "A2"
        if sheet != summary:
            sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="0F6B5C")
            cell.alignment = Alignment(vertical="center")
        for column in sheet.columns:
            width = max((len(str(cell.value or "")) for cell in column), default=0)
            sheet.column_dimensions[get_column_letter(column[0].column)].width = min(65, max(14, width + 2))
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()
