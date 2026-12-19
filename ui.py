"""Вёрстка отчёта: стили, форматирование чисел и HTML-блоки.

Здесь нет расчётов и обращений к Streamlit: функции получают готовые данные
и возвращают строку HTML. Всё, что пришло из Excel, экранируется через esc().
"""
from __future__ import annotations

from html import escape

NBSP = "\u00a0"

# С какого процента выполнения статус «близко к плану» (до порога threshold_percent).
NEAR_PERCENT = 80.0

CSS = """
<style>
:root {
  --page: #F5F7FA; --card: #FFFFFF; --navy: #1F3A5F; --ink: #1D2939; --soft: #667085;
  --line: #EAECF0; --track: #EEF1F5; --tint: #F7F9FC;
  --ok: #2E7D5B; --ok-bg: #E8F3EE; --bad: #C2453D; --bad-bg: #FBEAEA; --near: #B7791F; --near-bg: #FDF3E1;
  /* Три размера шрифта: заголовок, подзаголовок, обычный текст */
  --fs-1: 24px; --fs-2: 16px; --fs-3: 13px;
  --gap: 24px; --radius: 12px;
  --shadow: 0 1px 2px rgba(16, 24, 40, .04), 0 2px 8px rgba(16, 24, 40, .06);
  --font: Inter, "Segoe UI", system-ui, -apple-system, Roboto, Arial, sans-serif;
}

/* Служебные элементы Streamlit: кнопка Deploy, меню, полоса сверху, футер */
[data-testid="stAppDeployButton"], [data-testid="stMainMenu"], [data-testid="stToolbarActions"],
[data-testid="stDecoration"], [data-testid="stStatusWidget"], #MainMenu, footer { display: none !important; }
[data-testid="stHeader"] { background: transparent; }

/* Один шрифт везде, кроме значков Streamlit */
.stApp, .stApp :is(p, label, input, button, li, h1, h2, h3, div, span, td, th, textarea):not([data-testid="stIconMaterial"]) {
  font-family: var(--font);
}
.stApp { background: var(--page); color: var(--ink); font-size: var(--fs-3); }
.stApp :is([data-testid="stWidgetLabel"] p, [data-testid="stMarkdownContainer"] p, [data-baseweb="select"] *, input) {
  font-size: var(--fs-3);
}
.stApp [data-testid="stWidgetLabel"] p { color: var(--soft); font-weight: 600; }

[data-testid="stMainBlockContainer"], .block-container { max-width: 1320px; padding: 48px 32px 56px; }
.stMain [data-testid="stVerticalBlock"] { gap: var(--gap); }

/* Боковая панель с файлами */
[data-testid="stSidebar"] { background: var(--card); border-right: 1px solid var(--line); }
[data-testid="stSidebar"] [data-testid="stVerticalBlock"] { gap: 16px; }
[data-testid="stSidebar"] h2 { font-size: var(--fs-2); font-weight: 600; color: var(--navy); padding: 0; }
[data-testid="stFileUploaderDropzone"] { background: var(--tint); border: 1px dashed #D0D5DD; border-radius: var(--radius); }
/* Стандартные подписи загрузчика в Streamlit только на английском */
[data-testid="stFileUploaderDropzoneInstructions"] { display: none; }
[data-testid="stFileUploaderDropzone"] > span button,
[data-testid="stFileUploaderDropzone"] > button {
  font-size: 0; background: var(--navy); border: 0; border-radius: 8px; width: 100%;
}
[data-testid="stFileUploaderDropzone"] > span button > *,
[data-testid="stFileUploaderDropzone"] > button > * { display: none; }
[data-testid="stFileUploaderDropzone"] > span button::after,
[data-testid="stFileUploaderDropzone"] > button::after { content: "Выбрать файлы .xlsx"; font-size: var(--fs-3); color: #fff; font-weight: 600; }
.stApp ul.r-files { list-style: none; margin: 0; padding: 0; }
.stApp ul.r-files li { display: flex; justify-content: space-between; gap: 12px; margin: 0; padding: 8px 0;
  border-bottom: 1px solid var(--line); font-size: var(--fs-3); }
.stApp ul.r-files li:last-child { border-bottom: 0; }

/* Строка с названием и фильтрами */
.st-key-topbar { background: var(--card); border-radius: var(--radius); box-shadow: var(--shadow); padding: 16px 24px; }
.st-key-topbar [data-testid="stHorizontalBlock"] { gap: 16px; align-items: flex-end; }
.r-title h1 { font-size: var(--fs-1); font-weight: 700; color: var(--navy); margin: 0; padding: 0; line-height: 1.25; }
.r-title span { display: block; color: var(--soft); font-size: var(--fs-3); margin-top: 4px; }
.stApp :is([data-baseweb="select"] > div, div:has(> [data-testid="stMultiSelectTagsContainer"]),
  [data-baseweb="input"], [data-baseweb="base-input"], [data-baseweb="input"] input) {
  border-radius: 8px; border-color: #D0D5DD; background: var(--card) !important;
}
.stApp :is(.stSelectbox, .stMultiSelect, .stDateInput) div:not([data-baseweb="tag"]):not([data-baseweb="tag"] *) {
  background-color: transparent !important;
}
/* На узком экране название встаёт над фильтрами, фильтры переносятся */
@media (max-width: 1180px) {
  .st-key-topbar [data-testid="stHorizontalBlock"], .st-key-sheet_staff [data-testid="stHorizontalBlock"] { flex-wrap: wrap; }
  .st-key-topbar [data-testid="stColumn"]:first-child { flex: 1 1 100% !important; }
  .st-key-topbar [data-testid="stColumn"], .st-key-sheet_staff [data-testid="stColumn"] { min-width: 180px; }
}
[data-baseweb="tag"] { background: #E9EEF5 !important; border-radius: 6px; }
[data-baseweb="tag"] span { color: var(--navy); }
[data-testid="stDateInput"] > div > div { border-radius: 8px; }

/* Вкладки */
.stApp [role="tablist"] { gap: 24px; border-bottom: 1px solid var(--line); }
.stApp [role="tab"] { background: transparent; }
.stApp [role="tab"] p { font-size: var(--fs-3); font-weight: 600; color: var(--soft); }
.stApp [role="tab"][aria-selected="true"] p { color: var(--navy); }
.stApp [role="tab"] .react-aria-SelectionIndicator { background: var(--navy); }

/* Белые карточки */
.r-panel, [class*="st-key-sheet"] { background: var(--card); border-radius: var(--radius); box-shadow: var(--shadow); padding: 20px 24px; }
[class*="st-key-sheet"] [data-testid="stVerticalBlock"] { gap: 12px; }
.r-h { font-size: var(--fs-2); font-weight: 600; color: var(--navy); margin: 0 0 12px; }
[class*="st-key-sheet"] .r-h { margin: 0; }
.r-h small { font-size: var(--fs-3); font-weight: 400; color: var(--soft); margin-left: 8px; }
.r-note { color: var(--soft); font-size: var(--fs-3); line-height: 1.5; max-width: 80ch; margin: 8px 0 0; }
.r-warn { background: var(--near-bg); color: #7A5214; border-radius: var(--radius); padding: 12px 16px; font-size: var(--fs-3); }

/* Карточки KPI */
.r-kpis { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: var(--gap); }
.r-kpi { background: var(--card); border-radius: var(--radius); box-shadow: var(--shadow); padding: 20px 24px; margin: 0; }
.stApp .r-kpi dt { font-size: var(--fs-3); color: var(--soft); font-weight: 600; }
.stApp .r-kpi dd { margin: 0; }
.stApp .r-kpi .v { font-size: var(--fs-1); font-weight: 700; color: var(--ink); margin: 8px 0 4px; line-height: 1.2;
  font-variant-numeric: tabular-nums; }
.stApp .r-kpi .c { font-size: var(--fs-3); color: var(--soft); line-height: 1.4; }
.r-kpi .track { margin-top: 12px; }

/* Цвета статусов */
.stApp .v.ok, .ok > b { color: var(--ok); } .stApp .v.bad, .bad > b { color: var(--bad); } .stApp .v.near, .near > b { color: var(--near); }
.pill { display: inline-block; border-radius: 999px; padding: 2px 10px; font-weight: 600; font-size: var(--fs-3); white-space: nowrap; }
.pill.ok { background: var(--ok-bg); color: var(--ok); }
.pill.bad { background: var(--bad-bg); color: var(--bad); }
.pill.near { background: var(--near-bg); color: var(--near); }
.pill.mute { background: var(--track); color: var(--soft); }
.stApp .r-kpi .v .pill { font-size: var(--fs-2); padding: 4px 12px; }

/* Полоска выполнения */
.track { position: relative; height: 8px; min-width: 120px; flex: 1; background: var(--track); border-radius: 4px; overflow: hidden; }
.track i { position: absolute; left: 0; top: 0; bottom: 0; border-radius: 4px; background: var(--navy); }
.ok .track i, .track.ok i { background: var(--ok); }
.bad .track i, .track.bad i { background: var(--bad); }
.near .track i, .track.near i { background: var(--near); }
.r-prog { display: flex; align-items: center; gap: 12px; }
.r-prog b { min-width: 52px; text-align: right; font-weight: 600; font-variant-numeric: tabular-nums; }

/* Таблицы */
.r-wrap { overflow-x: auto; }
.r-t { width: 100%; border-collapse: collapse; font-size: var(--fs-3); font-variant-numeric: tabular-nums; }
.r-t th { text-align: left; font-weight: 600; color: var(--soft); vertical-align: bottom; padding: 10px 12px;
  border-bottom: 1px solid var(--line); background: transparent; }
.r-t td { padding: 12px; border-bottom: 1px solid var(--line); vertical-align: middle; }
.r-t tbody tr:last-child td { border-bottom: 0; }
.r-t tbody tr:hover td { background: var(--tint); }
.r-t tfoot td { font-weight: 600; background: var(--tint); border-bottom: 0; }
.r-t .n { text-align: right; white-space: nowrap; }
.r-t th.n { white-space: normal; min-width: 72px; }
.r-t .name, .r-t .st { white-space: nowrap; }
.r-t .wide { width: 28%; }
.r-t small { color: var(--soft); font-size: var(--fs-3); font-weight: 400; }
.r-t small.tag { background: var(--track); border-radius: 4px; padding: 1px 6px; margin-left: 6px; }
.r-t th small { display: block; }
.nw { white-space: nowrap; }
.mute { color: var(--soft); } .bad-text { color: var(--bad); font-weight: 600; }

/* Столбики по неделям */
.r-weeks { display: flex; gap: 8px; min-width: 640px; padding-top: 24px; }
.r-weeks .w { flex: 1; text-align: center; font-size: var(--fs-3); color: var(--soft); }
.r-weeks .box { position: relative; height: 140px; border-bottom: 1px solid #D0D5DD; }
.r-weeks .plan { position: absolute; left: 10%; right: 10%; bottom: 0; background: var(--track); border-top: 2px solid #98A2B3;
  border-radius: 4px 4px 0 0; }
.r-weeks .fact { position: absolute; left: 30%; right: 30%; bottom: 0; background: var(--navy); border-radius: 4px 4px 0 0; }
.r-weeks .ok .fact { background: var(--ok); } .r-weeks .bad .fact { background: var(--bad); } .r-weeks .near .fact { background: var(--near); }
.r-weeks b { position: absolute; left: 0; right: 0; color: var(--ink); font-weight: 600; padding-bottom: 4px; }
.r-weeks span { display: block; padding-top: 8px; white-space: nowrap; }
.r-legend { display: flex; flex-wrap: wrap; gap: 8px 24px; margin-top: 16px; color: var(--soft); }
.r-legend i { display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin-right: 6px; vertical-align: -1px; }

@media (max-width: 1000px) { .r-kpis { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
@media (max-width: 560px) { .r-kpis { grid-template-columns: 1fr; } [data-testid="stMainBlockContainer"] { padding: 48px 16px; } }
</style>
"""


def esc(value) -> str:
    return escape(str(value), quote=True)


def num(value: float, signed: bool = False) -> str:
    """1234.5 -> «1 234,5»; целые значения выводятся без дробной части."""
    value = round(float(value), 1) + 0.0
    text = f"{abs(value):,.1f}".replace(",", NBSP).replace(".", ",").removesuffix(",0")
    sign = "−" if value < 0 else "+" if signed and value > 0 else ""
    return sign + text


def percent(value: float) -> str:
    return f"{value:.1f}".replace(".", ",") + "%"


def plural(count: int, one: str, few: str, many: str) -> str:
    tail, tens = count % 10, count % 100
    if tail == 1 and tens != 11:
        word = one
    elif 2 <= tail <= 4 and not 12 <= tens <= 14:
        word = few
    else:
        word = many
    return f"{count}{NBSP}{word}"


def panel(*parts: str) -> str:
    return f'<section class="r-panel">{"".join(parts)}</section>'


def title(name: str, note: str) -> str:
    return f'<div class="r-title"><h1>{esc(name)}</h1><span>{esc(note)}</span></div>'


def heading(text: str, note: str = "") -> str:
    return f'<div class="r-h" role="heading" aria-level="2">{esc(text)}' + (f"<small>{esc(note)}</small>" if note else "") + "</div>"


def note(text: str) -> str:
    return f'<div class="r-note">{esc(text)}</div>'


def warning(text: str) -> str:
    return f'<div class="r-warn" role="status">{esc(text)}</div>'


def tone(completion: float | None, threshold: float) -> str:
    """Зелёный — выполнение, янтарный — близко к плану, красный — отставание."""
    if completion is None:
        return ""
    if completion >= threshold:
        return "ok"
    return "near" if completion >= min(NEAR_PERCENT, threshold) else "bad"


def status(completion: float | None, threshold: float) -> str:
    labels = {"ok": "Выполнен", "near": "Близко к плану", "bad": "Отставание"}
    css = tone(completion, threshold)
    if not css:
        return '<span class="pill mute">Нет плана</span>'
    text = "Перевыполнен" if css == "ok" and completion > threshold else labels[css]
    return f'<span class="pill {css}">{text}</span>'


def track(share: float, css: str = "", label: str = "") -> str:
    """Полоска заполнения: share от 0 до 1, больше единицы обрезается."""
    width = min(max(share, 0.0), 1.0) * 100
    aria = f' role="img" aria-label="{esc(label)}" title="{esc(label)}"' if label else ""
    return f'<div class="track {css}"{aria}><i style="width:{width:.2f}%"></i></div>'


def progress(completion: float | None, threshold: float) -> str:
    """Полоска выполнения плана с процентом справа."""
    if completion is None:
        return '<span class="mute">–</span>'
    css = tone(completion, threshold)
    return f'<div class="r-prog {css}">{track(completion / 100, label=percent(completion))}<b>{percent(completion)}</b></div>'


def kpi(name: str, value: str, caption: str = "", css: str = "", bar: str = "") -> str:
    return (f'<dl class="r-kpi"><dt>{esc(name)}</dt><dd class="v {css}">{value}</dd>'
            f'<dd class="c">{caption}</dd>{bar}</dl>')


def kpis(*cards: str) -> str:
    return f'<div class="r-kpis">{"".join(cards)}</div>'


def table(columns: list[tuple[str, str]], rows: list[list[str]], footer: list[str] | None = None) -> str:
    """columns: (заголовок, css-класс). Ячейки и заголовки — уже готовый HTML."""
    def line(cells, tag="td"):
        return "<tr>" + "".join(
            f'<{tag} class="{css}">{cell}</{tag}>' for cell, (_, css) in zip(cells, columns)) + "</tr>"

    html = f'<div class="r-wrap"><table class="r-t"><thead>{line([c[0] for c in columns], "th")}</thead>'
    html += "<tbody>" + "".join(line(row) for row in rows) + "</tbody>"
    if footer:
        html += f"<tfoot>{line(footer)}</tfoot>"
    return html + "</table></div>"


def weeks_chart(weeks: list[dict], threshold: float) -> str:
    """weeks: label, fact, plan (None, если книга плана не загружена)."""
    top = max([w["fact"] for w in weeks] + [w["plan"] or 0 for w in weeks] + [1])
    html = ""
    for week in weeks:
        fact, plan = week["fact"], week["plan"]
        css = tone(fact / plan * 100, threshold) if plan else ""
        height = fact / top * 100
        label = f'{week["label"]}: факт {num(fact)}' + (f", план {num(plan)}" if plan else "")
        html += f'<div class="w" title="{esc(label)}"><div class="box {css}">'
        if plan:
            html += f'<div class="plan" style="height:{plan / top * 100:.2f}%"></div>'
        if fact > 0:
            html += f'<div class="fact" style="height:max(2px,{height:.2f}%)"></div>'
        html += f'<b style="bottom:{height:.2f}%">{num(fact) if fact else ""}</b></div><span>{esc(week["label"])}</span></div>'
    legend = ""
    if any(w["plan"] for w in weeks):
        legend = ('<div class="r-legend"><span><i style="background:var(--track);border-top:2px solid #98A2B3"></i>План недели</span>'
                  '<span><i style="background:var(--ok)"></i>Выполнен</span>'
                  '<span><i style="background:var(--near)"></i>Близко к плану</span>'
                  '<span><i style="background:var(--bad)"></i>Отставание</span></div>')
    return f'<div class="r-wrap"><div class="r-weeks">{html}</div></div>{legend}'
