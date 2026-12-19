"""Вёрстка отчёта в концепции «Документ»: стили, HTML-блоки и графики Altair.

Здесь нет расчётов и обращений к Streamlit: функции получают готовые данные
и возвращают строку HTML или график. Всё, что пришло из Excel, экранируется через esc().
"""
from __future__ import annotations

from html import escape

import altair as alt
import pandas as pd

NBSP = "\u00a0"

# С какого процента выполнения статус «близко к плану» (до порога threshold_percent).
NEAR_PERCENT = 80.0

PAPER, CARD, LINE, RULE = "#F5F3EE", "#FFFFFF", "#E4E0D8", "#EDE9E1"
INK, MUTED, FAINT = "#1B2230", "#6B6F78", "#A9A59C"
ACCENT, ACCENT_HOVER = "#0F6B5C", "#0C5A4D"
PLAN_LINE = "#8A8272"
TONES = {  # цвет текста и фона пилюли
    "ok": ("#0F6B5C", "#E3F0EC"),
    "near": ("#B7791F", "#FBF1DE"),
    "bad": ("#B3261E", "#F8E6E4"),
    "": ("#6B6F78", "#EFEBE3"),
}
# Продукты: от изумрудного к серо-бежевому, без радуги.
PRODUCT_PALETTE = ["#0F6B5C", "#4E9384", "#93BFB3", "#B9AF9C", "#D6CEBF", "#8A8272"]
FONT = "Manrope, 'Segoe UI', sans-serif"

_FONT_FACES = "".join(
    f"@font-face {{ font-family: '{family}'; font-style: normal; font-weight: {weight}; font-display: swap;"
    f" src: url('/app/static/fonts/{file}') format('woff2'); unicode-range: {ranges}; }}\n"
    for family, weight, file, ranges in [
        ("Manrope", "200 800", "manrope-cyrillic-wght-normal.woff2", "U+0301, U+0400-045F, U+0490-0491, U+04B0-04B1, U+2116"),
        ("Manrope", "200 800", "manrope-latin-wght-normal.woff2", "U+0000-00FF, U+0131, U+0152-0153, U+02BB-02BC, U+02C6, U+02DA, U+02DC, U+0304, U+0308, U+0329, U+2000-206F, U+20AC, U+2122, U+2191, U+2193, U+2212, U+2215, U+FEFF, U+FFFD"),
        ("PT Serif", "400", "pt-serif-cyrillic-400-normal.woff2", "U+0301, U+0400-045F, U+0490-0491, U+04B0-04B1, U+2116"),
        ("PT Serif", "700", "pt-serif-cyrillic-700-normal.woff2", "U+0301, U+0400-045F, U+0490-0491, U+04B0-04B1, U+2116"),
        ("PT Serif", "400", "pt-serif-latin-400-normal.woff2", "U+0000-00FF, U+0131, U+0152-0153, U+02BB-02BC, U+02C6, U+02DA, U+02DC, U+0304, U+0308, U+0329, U+2000-206F, U+20AC, U+2122, U+2191, U+2193, U+2212, U+2215, U+FEFF, U+FFFD"),
        ("PT Serif", "700", "pt-serif-latin-700-normal.woff2", "U+0000-00FF, U+0131, U+0152-0153, U+02BB-02BC, U+02C6, U+02DA, U+02DC, U+0304, U+0308, U+0329, U+2000-206F, U+20AC, U+2122, U+2191, U+2193, U+2212, U+2215, U+FEFF, U+FFFD"),
    ])

CSS = "<style>\n" + _FONT_FACES + """
:root {
  --paper: #F5F3EE; --card: #FFFFFF; --line: #E4E0D8; --rule: #EDE9E1; --ink: #1B2230; --muted: #6B6F78;
  --accent: #0F6B5C; --accent-hover: #0C5A4D; --side: #1B2230; --side-text: #C9CED8; --side-line: #2E3646;
  --sans: Manrope, "Segoe UI", sans-serif; --serif: "PT Serif", Georgia, "Times New Roman", serif;
  --r: 10px;
}

/* Служебные элементы Streamlit */
[data-testid="stAppDeployButton"], [data-testid="stMainMenu"], [data-testid="stToolbarActions"],
[data-testid="stDecoration"], [data-testid="stStatusWidget"], #MainMenu, footer { display: none !important; }
[data-testid="stHeader"] { background: transparent; }

/* Шрифт интерфейса везде, кроме значков Streamlit */
.stApp, .stApp :is(p, label, input, button, li, div, span, td, th, textarea):not([data-testid="stIconMaterial"]) {
  font-family: var(--sans);
}
.stApp { background: var(--paper); color: var(--ink); font-size: 14px; font-variant-numeric: tabular-nums; }
[data-testid="stMainBlockContainer"], .block-container { max-width: 1280px; padding: 48px 40px 64px; }
.stMain [data-testid="stVerticalBlock"] { gap: 24px; }

/* ------------------------------------------------ Боковая панель */
[data-testid="stSidebar"] { background: var(--side); border-right: 0; }
[data-testid="stSidebar"] :is(p, span, label, li, div) { color: var(--side-text); }
[data-testid="stSidebarUserContent"] { padding-top: 8px; }
[data-testid="stSidebar"] [data-testid="stVerticalBlock"] { gap: 16px; }
.r-brand { padding: 0 0 4px; }
.stApp .r-brand b { display: block; font: 700 22px/1.2 var(--serif); color: #fff; letter-spacing: .01em; }
.stApp .r-brand span { display: block; margin-top: 4px; font-size: 12px; color: #8E95A3; }
.stApp .r-side-label { font-size: 11px; font-weight: 700; letter-spacing: .1em; text-transform: uppercase; color: #7D8494;
  padding-top: 8px; border-top: 1px solid var(--side-line); }
.stApp .r-side-foot { font-size: 12px; line-height: 1.5; color: #7D8494; padding-top: 12px; border-top: 1px solid var(--side-line); }
[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p { font-size: 12px; font-weight: 600; color: #9AA1AE; }

/* Разделы: белый текст и светлая полоса слева у активного */
[data-testid="stSidebar"] .stRadio [role="radiogroup"] { gap: 0; }
[data-testid="stSidebar"] .stRadio label { margin: 0; padding: 8px 12px; border-left: 2px solid transparent; border-radius: 0 6px 6px 0;
  cursor: pointer; width: 100%; }
[data-testid="stSidebar"] [data-testid="stRadioOption"] > div > div:first-child:not([data-testid]) { display: none; }
[data-testid="stSidebar"] .stRadio label p { font-size: 14px; font-weight: 500; color: var(--side-text); }
[data-testid="stSidebar"] .stRadio label:hover { background: rgba(255, 255, 255, .04); }
[data-testid="stSidebar"] .stRadio label:is([data-selected="true"], :has(input:checked)) {
  border-left-color: #E8E4DC; background: rgba(255, 255, 255, .06); }
[data-testid="stSidebar"] .stRadio label:is([data-selected="true"], :has(input:checked)) p { color: #fff; font-weight: 600; }

/* Загрузка файлов на тёмном фоне */
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] { background: rgba(255, 255, 255, .03);
  border: 1px dashed #3A4356; border-radius: 8px; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzoneInstructions"] { color: #7D8494; }
/* Обычная кнопка Streamlit, только цвета: текст и иконку не прячем, иначе в части браузеров
   (например, Яндекс Браузере) кнопка перестаёт нажиматься. */
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button {
  background: var(--accent); border-color: var(--accent); color: #fff; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button:hover,
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button:focus-visible {
  background: var(--accent-hover); border-color: var(--accent-hover); color: #fff; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button p { color: #fff; }
[data-testid="stSidebar"] [data-testid="stFileChip"] { background: rgba(255, 255, 255, .04); }
[data-testid="stSidebar"] [data-testid="stFileChip"] > div:first-child { background: rgba(255, 255, 255, .08); color: #9AA1AE; }
[data-testid="stSidebar"] [data-testid="stFileChip"] :is(small, span) { color: #7D8494; }

/* ------------------------------------------------ Заголовок страницы */
.r-page { display: flex; justify-content: space-between; align-items: flex-end; gap: 24px; flex-wrap: wrap;
  padding-bottom: 20px; border-bottom: 1px solid var(--line); }
.stApp .r-eyebrow { font-size: 12px; font-weight: 600; letter-spacing: .08em; text-transform: uppercase; color: var(--muted); }
.stApp .r-page h1 { font: 400 32px/1.15 var(--serif); color: var(--ink); margin: 8px 0 0; padding: 0; letter-spacing: -.005em; }
.stApp .r-page .r-aside { font-size: 13px; color: var(--muted); text-align: right; }

/* ------------------------------------------------ Карточки */
.r-card, [class*="st-key-card"] { background: var(--card); border: 1px solid var(--line); border-radius: var(--r);
  padding: 20px 24px; box-shadow: 0 1px 0 rgba(27, 34, 48, .03); }
[class*="st-key-card"] [data-testid="stVerticalBlock"] { gap: 12px; }
.stApp .r-h { font: 600 15px/1.3 var(--sans); color: var(--ink); margin: 0 0 4px; }
.stApp .r-h small { font-weight: 500; font-size: 13px; color: var(--muted); margin-left: 8px; }
.stApp .r-sub { font-size: 13px; color: var(--muted); margin: 0; }
.stApp .r-note { font-size: 13px; color: var(--muted); line-height: 1.5; margin: 0; max-width: 80ch; }
.stApp .r-notice { font-size: 13px; color: #6E4A12; background: #FBF1DE; border: 1px solid #F1E1C0; border-radius: 8px; padding: 12px 16px; }

/* KPI */
.r-kpis { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 16px; }
.r-kpi { background: var(--card); border: 1px solid var(--line); border-radius: var(--r); padding: 20px 24px; margin: 0; }
.stApp .r-kpi dt { font-size: 11px; font-weight: 700; letter-spacing: .08em; text-transform: uppercase; color: var(--muted); }
.stApp .r-kpi dd { margin: 0; }
.stApp .r-kpi .v { font: 600 32px/1.1 var(--sans); color: var(--ink); margin: 12px 0 8px; letter-spacing: -.02em; }
.stApp .r-kpi .v small { font-size: 14px; font-weight: 500; color: var(--muted); letter-spacing: 0; margin-left: 4px; }
.stApp .r-kpi .c { font-size: 13px; color: var(--muted); line-height: 1.45; }
.stApp :is(.v, b, span).ok { color: #0F6B5C; } .stApp :is(.v, b, span).near { color: #B7791F; } .stApp :is(.v, b, span).bad { color: #B3261E; }

/* Пилюли статусов */
.pill { display: inline-block; border-radius: 999px; padding: 4px 10px; font-size: 12px; font-weight: 600; line-height: 1.2; white-space: nowrap; }
.pill.ok { color: #0F6B5C; background: #E3F0EC; } .pill.near { color: #B7791F; background: #FBF1DE; }
.pill.bad { color: #B3261E; background: #F8E6E4; } .pill.mute { color: var(--muted); background: #EFEBE3; }

/* Подписи к графикам */
.r-legend { display: flex; flex-wrap: wrap; gap: 8px 20px; font-size: 12px; color: var(--muted); }
.r-legend i { display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin-right: 8px; vertical-align: -1px; }
.r-legend i.line { height: 2px; width: 16px; border-radius: 0; vertical-align: 3px; }
.r-legend i.dash { height: 0; width: 16px; border-top: 2px dashed; border-radius: 0; vertical-align: 3px; background: none; }
.r-legend i.tick { width: 2px; height: 12px; border-radius: 0; vertical-align: -2px; }
.r-share { width: 100%; border-collapse: collapse; font-size: 13px; }
.r-share td { padding: 8px 0; border-top: 1px solid var(--rule); }
.r-share tr:first-child td { border-top: 0; }
.r-share td + td { text-align: right; padding-left: 12px; white-space: nowrap; }
.r-share i { display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin-right: 8px; vertical-align: -1px; }
[class*="st-key-card_products"] [data-testid="stVegaLiteChart"], [class*="st-key-card_products"] .stVegaLiteChart { display: flex; justify-content: center; }

/* Карточка сотрудника */
.r-hero { display: grid; grid-template-columns: minmax(220px, 1fr) 2.2fr; gap: 32px; align-items: center; }
.stApp .r-big { font: 600 56px/1 var(--sans); letter-spacing: -.03em; }
.stApp .r-hero .r-big + div { margin-top: 12px; }
.r-progress { position: relative; height: 10px; background: #EFEBE3; border-radius: 5px; margin: 28px 0 8px; }
.r-progress > i { position: absolute; left: 0; top: 0; bottom: 0; border-radius: 5px; background: var(--accent); }
.r-progress.near > i { background: #B7791F; } .r-progress.bad > i { background: #B3261E; }
.r-progress > b { position: absolute; top: -6px; bottom: -6px; width: 2px; margin-left: -1px; background: var(--ink); }
.r-progress > span { position: absolute; bottom: 18px; transform: translateX(-50%); font-size: 12px; color: var(--ink); white-space: nowrap; font-weight: 600; }
.r-scale { display: flex; justify-content: space-between; font-size: 12px; color: var(--muted); }
.r-facts { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 16px; margin-top: 24px; padding-top: 16px; border-top: 1px solid var(--rule); }
.stApp .r-facts dt { font-size: 12px; color: var(--muted); }
.stApp .r-facts dd { margin: 4px 0 0; font-size: 18px; font-weight: 600; }

/* ------------------------------------------------ Таблицы */
.r-wrap { overflow-x: auto; }
.r-t { width: 100%; border-collapse: collapse; font-size: 13px; }
.r-t th { text-align: left; font-size: 11px; font-weight: 700; letter-spacing: .06em; text-transform: uppercase; color: var(--muted);
  padding: 8px 12px; border-bottom: 1px solid var(--line); vertical-align: bottom; }
.r-t td { padding: 10px 12px; border-bottom: 1px solid var(--rule); vertical-align: middle; }
.r-t.dense td { padding: 7px 12px; }
.r-t.dense th { text-transform: none; letter-spacing: 0; font-size: 12px; font-weight: 600; padding: 8px 10px; }
.r-t.dense td { padding-left: 10px; padding-right: 10px; }
.r-t tbody tr:last-child td { border-bottom: 0; }
.r-t tbody tr:hover td { background: #FAF8F4; }
.r-t tfoot td { font-weight: 700; border-top: 1px solid var(--line); border-bottom: 0; }
.r-t .n { text-align: right; white-space: nowrap; } .r-t th.n { white-space: normal; }
.r-t .name { white-space: nowrap; }
.r-t small { font-size: 12px; color: var(--muted); font-weight: 500; }
.r-t th small { display: block; text-transform: none; letter-spacing: 0; font-weight: 500; margin-top: 2px; }
.r-t small.tag { margin-left: 8px; padding: 1px 6px; border: 1px solid var(--line); border-radius: 4px; font-size: 11px; }
.r-t .zero { color: #C3BEB4; }
.mute { color: var(--muted); }

/* ------------------------------------------------ Поля ввода в основной части */
.stMain [data-testid="stWidgetLabel"] p { font-size: 12px; font-weight: 600; color: var(--muted); }

@media (max-width: 1100px) {
  .r-kpis, .r-facts { grid-template-columns: repeat(2, minmax(0, 1fr)); }
  .r-hero { grid-template-columns: 1fr; gap: 8px; }
}
@media (max-width: 640px) {
  .r-kpis { grid-template-columns: 1fr; }
  [data-testid="stMainBlockContainer"] { padding: 48px 16px; }
}
</style>
"""


# ---------------------------------------------------------------- Текст и числа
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


# ---------------------------------------------------------------- Статусы
def tone(completion: float | None, threshold: float) -> str:
    """ok — выполнен, near — близко к плану (от 80%), bad — отставание, пусто — плана нет."""
    if completion is None:
        return ""
    if completion >= threshold:
        return "ok"
    return "near" if completion >= min(NEAR_PERCENT, threshold) else "bad"


def status(completion: float | None, threshold: float) -> str:
    css = tone(completion, threshold)
    if not css:
        return '<span class="pill mute">Нет плана</span>'
    text = {"ok": "Выполнен", "near": "Близко к плану", "bad": "Отставание"}[css]
    if css == "ok" and completion > threshold:
        text = "Перевыполнен"
    return f'<span class="pill {css}">{text}</span>'


# ---------------------------------------------------------------- HTML-блоки
def brand(name: str, note: str) -> str:
    return f'<div class="r-brand"><b>{esc(name)}</b><span>{esc(note)}</span></div>'


def side_label(text: str) -> str:
    return f'<div class="r-side-label">{esc(text)}</div>'


def side_foot(text: str) -> str:
    return f'<div class="r-side-foot">{esc(text)}</div>'


def page(eyebrow: str, title: str, aside: str = "") -> str:
    right = f'<div class="r-aside">{aside}</div>' if aside else ""
    return (f'<header class="r-page"><div><div class="r-eyebrow">{esc(eyebrow)}</div>'
            f'<h1>{esc(title)}</h1></div>{right}</header>')


def card(*parts: str) -> str:
    return f'<section class="r-card">{"".join(parts)}</section>'


def heading(text: str, note: str = "") -> str:
    return f'<div class="r-h" role="heading" aria-level="2">{esc(text)}' + (f"<small>{esc(note)}</small>" if note else "") + "</div>"


def sub(text: str) -> str:
    return f'<p class="r-sub">{esc(text)}</p>'


def note(text: str) -> str:
    return f'<p class="r-note">{esc(text)}</p>'


def notice(text: str) -> str:
    return f'<div class="r-notice" role="status">{esc(text)}</div>'


def kpi(name: str, value: str, caption: str = "", css: str = "") -> str:
    return f'<dl class="r-kpi"><dt>{esc(name)}</dt><dd class="v {css}">{value}</dd><dd class="c">{caption}</dd></dl>'


def kpis(*cards: str) -> str:
    return f'<div class="r-kpis">{"".join(cards)}</div>'


def legend(items: list[tuple[str, str, str]]) -> str:
    """items: (вид значка box/line/dash/tick, цвет, подпись)."""
    marks = "".join(
        f'<span><i class="{kind}" style="{"border-color" if kind == "dash" else "background"}:{color}"></i>{esc(label)}</span>'
        for kind, color, label in items)
    return f'<div class="r-legend">{marks}</div>'


STATUS_LEGEND = [("box", TONES["ok"][0], "Выполнен"), ("box", TONES["near"][0], "Близко к плану (80–99%)"),
                 ("box", TONES["bad"][0], "Отставание"), ("tick", INK, "План на сегодня")]


def table(columns: list[tuple[str, str]], rows: list[list[str]], footer: list[str] | None = None,
          dense: bool = False) -> str:
    """columns: (заголовок, css-класс). Ячейки и заголовки — уже готовый HTML."""
    def line(cells, tag="td"):
        return "<tr>" + "".join(
            f'<{tag} class="{css}">{cell}</{tag}>' for cell, (_, css) in zip(cells, columns)) + "</tr>"

    html = f'<div class="r-wrap"><table class="r-t{" dense" if dense else ""}"><thead>{line([c[0] for c in columns], "th")}</thead>'
    html += "<tbody>" + "".join(line(row) for row in rows) + "</tbody>"
    if footer:
        html += f"<tfoot>{line(footer)}</tfoot>"
    return html + "</table></div>"


def share_list(items: list[tuple[str, str, float, int]], total: float) -> str:
    """Расшифровка кольцевой диаграммы: (цвет, продукт, баллы, продаж)."""
    rows = "".join(
        f'<tr><td><i style="background:{color}"></i>{esc(name)}</td>'
        f'<td>{num(points)}</td><td class="mute">{percent(points / total * 100) if total else "–"}</td></tr>'
        for color, name, points, _ in items)
    return f'<table class="r-share">{rows}</table>'


def hero(completion: float | None, threshold: float, fact: float, plan_now: float | None,
         plan_period: float | None, facts: list[tuple[str, str]],
         no_plan: str = "Сотрудника нет в книге плана: процент выполнения не считается.") -> str:
    """Большая цифра выполнения, статус и полоса: факт от плана периода, риска — план на сегодня."""
    css = tone(completion, threshold)
    big = percent(completion) if completion is not None else "–"
    left = (f'<div><div class="r-eyebrow">Выполнение плана на сегодня</div>'
            f'<div class="r-big {css}" style="margin-top:12px">{big}</div><div>{status(completion, threshold)}</div></div>')
    if plan_period:
        width = min(fact / plan_period * 100, 100)
        mark = min((plan_now or 0) / plan_period * 100, 100)
        bar = (f'<div class="r-progress {css}" role="img" aria-label="Факт {num(fact)} из {num(plan_period)}">'
               f'<i style="width:{width:.2f}%"></i><b style="left:{mark:.2f}%"></b>'
               f'<span style="left:{min(max(mark, 8), 92):.2f}%">сегодня {num(plan_now or 0)}</span></div>'
               f'<div class="r-scale"><span>0</span><span>план периода {num(plan_period)}</span></div>')
    else:
        bar = note(no_plan)
    rest = "".join(f"<dl><dt>{esc(k)}</dt><dd>{v}</dd></dl>" for k, v in facts)
    return f'<section class="r-card"><div class="r-hero">{left}<div>{bar}</div></div><div class="r-facts">{rest}</div></section>'


# ---------------------------------------------------------------- Графики Altair
def _style(chart: alt.TopLevelMixin) -> alt.TopLevelMixin:
    return (chart.configure(background="transparent", font=FONT, padding={"left": 0, "right": 4, "top": 4, "bottom": 0})
            .configure_view(stroke=None)
            .configure_axis(labelColor=MUTED, titleColor=MUTED, labelFont=FONT, titleFont=FONT, labelFontSize=12,
                            titleFontSize=12, titleFontWeight=500, gridColor=RULE, domainColor=LINE, tickColor=LINE,
                            labelPadding=6, titlePadding=12)
            .configure_text(font=FONT))


def staff_chart(rows: list[dict]) -> alt.TopLevelMixin:
    """rows: name, fact, plan (на сегодня или None), tone, label. Порядок строк сохраняется."""
    data = pd.DataFrame(rows)
    data["plan_x"] = data["plan"].fillna(0.0)
    data["end"] = data[["fact", "plan_x"]].max(axis=1)
    data["tone"] = data["tone"].replace("", "none")
    data["fact_text"], data["plan_text"] = data["fact"].map(num), data["plan"].map(lambda v: num(v) if pd.notna(v) else "–")
    top = float(data["end"].max()) or 1.0
    colors = alt.Scale(domain=["ok", "near", "bad", "none"], range=[TONES["ok"][0], TONES["near"][0], TONES["bad"][0], FAINT])
    base = alt.Chart(data).encode(
        y=alt.Y("name:N", sort=list(data["name"]), title=None,
                axis=alt.Axis(domain=False, ticks=False, labelLimit=260, labelFontSize=13, labelColor=INK, labelPadding=12)),
        tooltip=[alt.Tooltip("name:N", title="Сотрудник"), alt.Tooltip("fact_text:N", title="Факт, баллов"),
                 alt.Tooltip("plan_text:N", title="План на сегодня"), alt.Tooltip("label:N", title="Выполнение")])
    x_scale = alt.Scale(domain=[0, top * 1.16], nice=False)
    bars = base.mark_bar(height=12, cornerRadiusEnd=2).encode(
        x=alt.X("fact:Q", title="Баллы", scale=x_scale,
                axis=alt.Axis(grid=True, tickCount=5, format="d", domain=False, ticks=False)),
        color=alt.Color("tone:N", scale=colors, legend=None))
    ticks = base.transform_filter("datum.plan_x > 0").mark_tick(thickness=2, size=22, color=INK).encode(x="plan_x:Q")
    labels = base.mark_text(align="left", dx=10, fontSize=12, fontWeight=600).encode(
        x="end:Q", text="label:N", color=alt.Color("tone:N", scale=colors, legend=None))
    return _style((bars + ticks + labels).properties(height=30 * len(data) + 24))


def donut(items: list[tuple[str, str, float, int]], total: float) -> alt.TopLevelMixin:
    """items: (цвет, продукт, баллы, продаж) в порядке убывания баллов."""
    data = pd.DataFrame(items, columns=["color", "name", "points", "sales"])
    data["order"] = range(len(data))
    data["points_text"] = data["points"].map(num)
    data["share_text"] = (data["points"] / total * 100).map(percent) if total else "–"
    arc = alt.Chart(data).mark_arc(innerRadius=66, outerRadius=104, stroke=CARD, strokeWidth=2).encode(
        theta=alt.Theta("points:Q", stack=True),
        order=alt.Order("order:Q"),
        color=alt.Color("name:N", scale=alt.Scale(domain=list(data["name"]), range=list(data["color"])), legend=None),
        tooltip=[alt.Tooltip("name:N", title="Продукт"), alt.Tooltip("points_text:N", title="Баллов"),
                 alt.Tooltip("share_text:N", title="Доля"), alt.Tooltip("sales:Q", title="Продаж")])
    value = alt.Chart(pd.DataFrame({"t": [num(total)]})).mark_text(
        dy=-6, fontSize=26, fontWeight=600, color=INK).encode(text="t:N")
    caption = alt.Chart(pd.DataFrame({"t": ["баллов"]})).mark_text(dy=18, fontSize=12, color=MUTED).encode(text="t:N")
    return _style((arc + value + caption).properties(width=232, height=232))


def timeline_chart(rows: list[dict], fact_name: str = "Факт", plan_name: str = "План") -> alt.TopLevelMixin:
    """rows: label, fact (накопленный, None после сегодняшнего дня), plan (накопленный или None)."""
    data = pd.DataFrame(rows)
    order = list(data["label"])
    long = data.melt(id_vars=["label"], value_vars=["fact", "plan"], var_name="series", value_name="value").dropna()
    long["series"] = long["series"].map({"fact": fact_name, "plan": plan_name})
    long["value_text"] = long["value"].map(num)
    x = alt.X("label:O", sort=order, title=None,
              axis=alt.Axis(labelAngle=0, ticks=False, domainColor=LINE, labelOverlap="greedy", labelSeparation=8))
    y = alt.Y("value:Q", title="Баллы, накопленным итогом", axis=alt.Axis(format="d", tickCount=5, domain=False, ticks=False))
    colors = alt.Scale(domain=[fact_name, plan_name], range=[ACCENT, PLAN_LINE])
    base = alt.Chart(long).encode(x=x, y=y, color=alt.Color("series:N", scale=colors, legend=None),
                                  tooltip=[alt.Tooltip("label:N", title="По"), alt.Tooltip("series:N", title="Ряд"),
                                           alt.Tooltip("value_text:N", title="Баллов")])
    area = base.transform_filter(f"datum.series == '{fact_name}'").mark_area(opacity=0.07, color=ACCENT, interpolate="monotone")
    lines = base.mark_line(strokeWidth=2, interpolate="monotone").encode(
        strokeDash=alt.StrokeDash("series:N", scale=alt.Scale(domain=[fact_name, plan_name], range=[[1, 0], [5, 4]]), legend=None))
    dots = base.transform_filter(f"datum.series == '{fact_name}'").mark_point(filled=True, size=36, opacity=1)
    return _style((area + lines + dots).properties(height=260))


def product_bars(items: list[tuple[str, float, int]]) -> alt.TopLevelMixin:
    """items: (продукт, баллы, продаж). Полосы лежат горизонтально: длинные названия читаются целиком.

    Продукты без утверждённого норматива дают 0 баллов, у них подписано только число продаж.
    """
    data = pd.DataFrame(items, columns=["name", "points", "sales"])
    data["sales_text"] = data["sales"].map(lambda s: plural(int(s), "продажа", "продажи", "продаж"))
    data["label"] = [f"{num(p)} · {s}" if p > 0 else f"0 · {s}" for p, s in zip(data["points"], data["sales_text"])]
    top = float(data["points"].max()) or 1.0
    base = alt.Chart(data).encode(
        y=alt.Y("name:N", sort=list(data["name"]), title=None,
                axis=alt.Axis(domain=False, ticks=False, labelColor=INK, labelFontSize=13, labelLimit=200, labelPadding=12)),
        tooltip=[alt.Tooltip("name:N", title="Продукт"), alt.Tooltip("points:Q", title="Баллов", format="d"),
                 alt.Tooltip("sales_text:N", title="Продаж")])
    bars = base.mark_bar(height=14, cornerRadiusEnd=2, color=ACCENT).encode(
        x=alt.X("points:Q", title="Баллы", scale=alt.Scale(domain=[0, top * 1.9], nice=False),
                axis=alt.Axis(format="d", tickCount=4, domain=False, ticks=False, grid=True)))
    text = base.mark_text(align="left", dx=8, fontSize=12, color=MUTED).encode(x="points:Q", text="label:N")
    return _style((bars + text).properties(height=34 * len(data) + 28))
