"""Вёрстка отчёта: стили, форматирование чисел и HTML-таблицы.

Здесь нет расчётов и обращений к Streamlit: функции получают готовые данные
и возвращают строку HTML. Всё, что пришло из Excel, экранируется через esc().
"""
from __future__ import annotations

from html import escape

NBSP = " "

# Цвета продуктов по порядку из config.json. Проверены на различимость при дальтонизме;
# красный и зелёный не используются: они заняты статусом плана.
PRODUCT_COLORS = ["#2a6fc4", "#c98500", "#0b8f9c", "#6a45b5", "#a08a1c", "#c94f94"]
OTHER_COLOR = "#75869a"

CSS = """
<style>
:root {
  --ink: #16263a; --soft: #55657a; --line: #dbe2ea; --track: #dfe6ee;
  --navy: #12304d; --amber: #f0b03f; --page: #e6ecf2; --tint: #edf3f9;
  --ok: #1d7a46; --bad: #bf3426; --accent: #2a6fc4;
  --num: Bahnschrift, "DIN Alternate", "Segoe UI", sans-serif;
}
.stApp, .stApp :is(p, label, input, button, li, h1, h2, h3) { font-family: "Segoe UI", Tahoma, Arial, sans-serif; }
.stApp { color: var(--ink); background: var(--page); }
[data-testid="stHeader"] { background: transparent; }
[data-testid="stMainBlockContainer"], .block-container { max-width: 1320px; padding: 2.2rem clamp(1rem, 3vw, 2.6rem) 4rem; }
[data-testid="stSidebar"] { background: var(--navy); border-right: 0; }
[data-testid="stSidebar"] :is(h2, [data-testid="stWidgetLabel"] p) { color: #fff; }
[data-testid="stSidebar"] [data-testid="stWidgetLabel"] :is(button, svg) { color: #b9c9da !important; stroke: #b9c9da !important; }
[data-testid="stRadio"] [role="radiogroup"] { gap: .3rem .9rem; }
[data-testid="stSidebarCollapseButton"] * { color: #fff; }
[data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] { background: #fff; border: 0; }
[data-testid="stSidebar"] .r-note { color: #b9c9da; }

/* Белые листы на цветном фоне */
.r-panel, [class*="st-key-sheet"] { background: #fff; border-radius: 6px; padding: 1.1rem 1.3rem 1.2rem; }
.r-panel > .r-h:first-child, [class*="st-key-sheet"] .r-h { margin-top: 0; }
[data-baseweb="tab"] p, [role="tab"] p { font-size: 1rem; font-weight: 600; }
[data-testid="stSidebar"] h2 { font-size: 1.05rem; font-weight: 600; padding: 0 0 .2rem; }

/* Стандартные подписи загрузчика в Streamlit только на английском */
[data-testid="stFileUploaderDropzoneInstructions"] { display: none; }
[data-testid="stFileUploaderDropzone"] { border-radius: 4px; }
[data-testid="stFileUploaderDropzone"] > span button,
[data-testid="stFileUploaderDropzone"] > button { font-size: 0; }
[data-testid="stFileUploaderDropzone"] > span button > *,
[data-testid="stFileUploaderDropzone"] > button > * { display: none; }
[data-testid="stFileUploaderDropzone"] > span button::after,
[data-testid="stFileUploaderDropzone"] > button::after { content: "Выбрать .xlsx"; font-size: .9rem; }

.r-head { display: flex; justify-content: space-between; align-items: baseline; gap: 1rem; flex-wrap: wrap;
  background: var(--navy); border-bottom: 5px solid var(--amber); border-radius: 6px; padding: 1.15rem 1.3rem 1rem; }
.stApp .r-head h1 { font: 600 1.9rem/1.2 var(--num); margin: 0; padding: 0; color: #fff; }
.r-head span { color: #d3deea; font-size: .95rem; }
.r-h { font-size: 1.08rem; font-weight: 600; margin: 1.4rem 0 .5rem; }
.r-h small { font-weight: 400; color: var(--soft); font-size: .85rem; margin-left: .5rem; }
.r-note { color: var(--soft); font-size: .88rem; line-height: 1.5; max-width: 75ch; margin: .4rem 0; }
.r-warn { background: #fdf0d0; border-left: 5px solid var(--amber); border-radius: 4px; padding: .6rem .9rem; font-size: .9rem; margin: .5rem 0; }

.r-sum { display: grid; grid-template-columns: minmax(280px, 1.7fr) repeat(3, minmax(110px, 1fr)); gap: 1.8rem;
  align-items: end; padding: 1.3rem; border-radius: 6px; background: #d8e6f6; }
.r-sum.ok { background: #d3ecda; color: inherit; } .r-sum.bad { background: #f9dcd5; color: inherit; }
.r-sum .bar .t { background: #fff; } .r-sum .mute, .r-sum dt, .stApp .r-sum .of { color: #3f4e60; }
.r-sum .big { font: 600 2.9rem/1 var(--num); }
.r-sum .of { color: var(--soft); font-size: .95rem; margin-left: .6rem; }
.stApp .r-sum dl { margin: 0; } .r-sum dt { color: var(--soft); font-size: .85rem; }
.stApp .r-sum dd { margin: .15rem 0 0; font: 600 1.45rem/1.1 var(--num); }
.r-sum .bar { margin-top: .7rem; height: 10px; }

.ok { color: var(--ok); } .bad { color: var(--bad); } .mute { color: var(--soft); }
.bar { position: relative; height: 12px; min-width: 110px; }
.bar i { position: absolute; left: 0; top: 0; bottom: 0; display: block; }
.bar .t { background: var(--track); } .bar .f { background: var(--c, var(--accent)); border-radius: 0 3px 3px 0; top: 2px; bottom: 2px; }
.bar.ok .f { background: var(--ok); } .bar.bad .f { background: var(--bad); }
.bar .m { width: 2px; background: var(--ink); top: -2px; bottom: -2px; margin-left: -2px; }

.r-wrap { overflow-x: auto; }
.r-t { width: 100%; border-collapse: collapse; font-size: .92rem; font-variant-numeric: tabular-nums; }
.r-t th { text-align: left; font-weight: 600; font-size: .83rem; color: var(--soft); vertical-align: bottom;
  padding: .5rem .6rem; background: var(--tint); }
.r-t td { padding: .5rem .6rem; border-bottom: 1px solid var(--line); vertical-align: middle; }
.r-t tbody tr:hover td { background: #f6f9fc; }
.r-t .n { text-align: right; white-space: nowrap; } .r-t th small, .r-t td small { color: var(--soft); font-weight: 400; }
.r-t td small { font-size: .8rem; } .r-t .wide { width: 26%; }
.r-t tfoot td { font-weight: 600; border-bottom: 0; background: var(--tint); }
.r-t td small.tag { background: #d8e6f6; color: #1f4e79; border-radius: 3px; padding: .05rem .35rem; margin-left: .3rem; }
.nw { white-space: nowrap; }
.sw { display: inline-block; width: 11px; height: 11px; border-radius: 3px; margin-right: .5rem; background: var(--c); }
.pill { display: inline-block; border-radius: 3px; padding: .1rem .5rem; font-weight: 600; font-size: .85rem; }
.pill.ok { background: #d3ecda; color: #14602f; } .pill.bad { background: #f9dcd5; color: #a02a1c; } .pill.mute { background: var(--tint); }
.r-sum .pill { background: none; padding: 0; font-size: inherit; }
.r-files .mute { white-space: nowrap; }
.r-t .name { white-space: nowrap; } .r-t .st { white-space: nowrap; }

.r-weeks { display: flex; gap: 6px; min-width: 640px; padding-top: 1.4rem; }
.r-weeks .w { flex: 1; text-align: center; font-size: .75rem; color: var(--soft); }
.r-weeks .box { position: relative; height: 130px; border-bottom: 1px solid var(--ink); }
.r-weeks .plan { position: absolute; left: 0; right: 0; bottom: 0; background: var(--track); border-top: 2px solid #7f93a8; }
.r-weeks .fact { position: absolute; left: 22%; right: 22%; bottom: 0; background: var(--accent); border-radius: 3px 3px 0 0; }
.r-weeks .ok .fact { background: var(--ok); } .r-weeks .bad .fact { background: var(--bad); }
.r-weeks b { position: absolute; left: 0; right: 0; color: var(--ink); font-size: .82rem; padding-bottom: 3px; }
.r-weeks span { display: block; padding-top: .3rem; white-space: nowrap; }

.stApp ul.r-files { list-style: none; margin: 0; padding: 0; font-size: .88rem; }
.stApp ul.r-files li { display: flex; justify-content: space-between; gap: .6rem; margin: 0; font-size: .88rem; padding: .32rem 0; border-bottom: 1px solid #2b4a69; color: #fff; }
.r-files .mute { color: #a9bbce; }

@media (max-width: 900px) {
  .r-sum { grid-template-columns: repeat(3, 1fr); gap: 1rem; } .r-sum > :first-child { grid-column: 1 / -1; }
}
@media (max-width: 520px) { .stApp .r-sum dd { font-size: 1.15rem; } .r-sum .big { font-size: 2.3rem; } }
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


def swatch(color: str, name: str) -> str:
    return f'<span class="nw"><span class="sw" style="--c:{color}"></span>{esc(name)}</span>'


def heading(title: str, note: str = "") -> str:
    return f'<div class="r-h" role="heading" aria-level="2">{esc(title)}' + (f"<small>{esc(note)}</small>" if note else "") + "</div>"


def note(text: str) -> str:
    return f'<div class="r-note">{esc(text)}</div>'


def warning(text: str) -> str:
    return f'<div class="r-warn">{esc(text)}</div>'


def tone(completion: float | None, threshold: float) -> str:
    """Цвет по ТЗ: зелёный — выполнение, красный — отставание."""
    if completion is None:
        return ""
    return "ok" if completion >= threshold else "bad"


def status(completion: float | None, threshold: float) -> str:
    if completion is None:
        return '<span class="pill mute">Нет плана</span>'
    if completion < threshold:
        return '<span class="pill bad">Отставание</span>'
    return f'<span class="pill ok">{"Перевыполнен" if completion > 100 else "Выполнен"}</span>'


def bar(fact: float, plan: float | None, scale: float, css: str = "", color: str = "") -> str:
    """Факт поверх плана в общей шкале; чёрная риска отмечает план."""
    scale = scale or 1
    parts = ""
    if plan:
        width = min(plan / scale * 100, 100)
        parts += f'<i class="t" style="width:{width:.2f}%"></i>'
    if fact > 0:
        parts += f'<i class="f" style="width:max(2px,{min(fact / scale * 100, 100):.2f}%)"></i>'
    if plan:
        parts += f'<i class="m" style="left:{width:.2f}%"></i>'
    label = f"Факт {num(fact)}" + (f", план {num(plan)}" if plan else "")
    paint = f' style="--c:{color}"' if color else ""
    return f'<div class="bar {css}"{paint} role="img" aria-label="{label}" title="{label}">{parts}</div>'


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


def summary(fact: float, plan: float | None, completion: float | None, threshold: float,
            facts: list[tuple[str, str]]) -> str:
    css = tone(completion, threshold)
    if completion is None:
        main = f'<span class="big">{num(fact)}</span><span class="of">баллов, план не задан</span>'
    else:
        main = (f'<span class="big {css}">{percent(completion)}</span>'
                f'<span class="of">{num(fact)} из {num(plan)} баллов</span>'
                + bar(fact, plan, max(fact, plan), css))
    rest = "".join(f"<dl><dt>{esc(name)}</dt><dd>{value}</dd></dl>" for name, value in facts)
    return f'<div class="r-sum {css}"><div>{main}</div>{rest}</div>'


def weeks_chart(weeks: list[dict], threshold: float) -> str:
    """weeks: label, fact, plan (None, если книга плана не загружена)."""
    top = max([w["fact"] for w in weeks] + [w["plan"] or 0 for w in weeks] + [1])
    html = ""
    for week in weeks:
        fact, plan = week["fact"], week["plan"]
        css = tone(fact / plan * 100, threshold) if plan else ""
        height = fact / top * 100
        title = f'{week["label"]}: факт {num(fact)}' + (f", план {num(plan)}" if plan else "")
        html += f'<div class="w" title="{title}"><div class="box {css}">'
        if plan:
            html += f'<div class="plan" style="height:{plan / top * 100:.2f}%"></div>'
        if fact > 0:
            html += f'<div class="fact" style="height:max(2px,{height:.2f}%)"></div>'
        html += f'<b style="bottom:{height:.2f}%">{num(fact) if fact else ""}</b></div><span>{week["label"]}</span></div>'
    return f'<div class="r-wrap"><div class="r-weeks">{html}</div></div>'
