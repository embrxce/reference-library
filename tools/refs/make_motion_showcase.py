"""Витрина эффектов и приёмов второй волны: animations/more-animations.pptx. Открой в PowerPoint и нажми F5.

    python tools/refs/make_motion_showcase.py
"""
import pathlib, sys
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
from pptx_kit import Deck, STYLES, M, W, TOP, BOTTOM, mix
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches
import pptx_motion as motion
from extend_animations import NEW

ROOT = pathlib.Path(__file__).resolve().parents[2]
d = Deck(STYLES["clean-blue"], "Витрина анимаций: вторая волна")
S = d.S
d.cover("Ещё 42 анимации для деловых презентаций", "30 эффектов и 12 готовых приёмов, плюс spotlight и swap одной строкой. Нажми F5: каждый слайд показывает один приём",
        "animations/library.json · pptx_motion.py", kicker="Витрина", photo=False)


def card(s, label, sub=""):
    b = d.box(s, 4.4, 2.5, 4.5, 2.4, fill=S["accent"], radius=0.12, name="Образец")
    d.text(s, 4.4, 2.5, 4.5, 2.4, label, 26, "FFFFFF", bold=True, align="c", anchor="m")
    if sub: d.text(s, M, 6.2, W - 2 * M, 0.5, sub, 13, S["muted"], align="c")
    return b


for e in NEW:
    if e["kind"] != "effect": continue
    s = d.slide(f"{e['name_ru']} · {e['key']}")
    d.text(s, M, 1.35, W - 2 * M, 0.5, e["use"], 15, S["muted"])
    if e["group"] == "Путь перемещения":
        b = d.box(s, 2.0, 3.0, 1.4, 1.4, fill=S["accent"], radius=0.7, shape=MSO_SHAPE.OVAL)
        d.text(s, M, 6.2, W - 2 * M, 0.5, f"{e['group']} · business {e['business']} · {e['dur_ms']} мс", 13, S["muted"], align="c")
        trig = "after"
    else:
        b = d.text(s, 3.4, 2.4, 6.5, 2.6, "Выручка выросла на 23 %", 40, S["ink"], font=S["head"], align="c", anchor="m") if e["key"] in ("font_color", "underline", "bold_reveal") else card(s, e["name_en"], f"{e['group']} · business {e['business']} · {e['dur_ms']} мс")
        if e["key"] == "line_color": b.line.color.rgb = __import__("pptx").dml.color.RGBColor.from_string(S["line"]); b.line.width = Inches(0.05)
        trig = "after"
    t = motion.Timeline(s)
    if e["group"] == "Исчезновение":
        t.add(b, e["key"], "click")
    else:
        t.add(b, e["key"], trig, color=S["accent"] if e["key"] in ("font_color", "line_color") else None)
    t.save()

# ---------- приёмы ----------
s = d.slide("Полоса прогресса · progress_bar")
d.box(s, M, 3.2, W - 2 * M, 0.5, fill=S["card"], radius=0.25)
f = d.box(s, M, 3.2, (W - 2 * M) * 0.72, 0.5, fill=S["accent"], radius=0.25, name="Заливка")
lab = d.text(s, M, 3.9, W - 2 * M, 0.6, "72 % плана года", 22, S["ink"], bold=True)
motion.progress_bar(s, f, lab)

s = d.slide("Волна по сетке · stagger_grid")
tiles = [d.box(s, 3.2 + (i % 3) * 2.4, TOP + (i // 3) * 1.6, 2.2, 1.4, fill=mix(S["accent"], "FFFFFF", (i % 3 + i // 3) * 0.15), radius=0.1) for i in range(9)]
motion.stagger_grid(s, tiles, cols=3)

s = d.slide("Схема собирается · build_diagram")
nodes, links = [], []
for i, name in enumerate(["Заявка", "Проверка", "Договор", "Запуск"]):
    x = M + 0.3 + i * 3.1
    n = d.box(s, x, 3.2, 2.2, 1.1, fill=S["accent"] if i == 3 else S["card"], radius=0.1)
    d.text(s, x, 3.2, 2.2, 1.1, name, 18, "FFFFFF" if i == 3 else S["ink"], bold=True, align="c", anchor="m")
    nodes.append(n)
    if i: links.append(d.line(s, x - 0.9, 3.75, x, 3.75, S["ink"], 2))
motion.build_diagram(s, nodes, links)

s = d.slide("Выноски вокруг объекта · callouts")
tgt = d.photo(s, 4.6, 2.2, 4.1, 3.4, "Изделие")
cs = [d.box(s, x, y, 2.6, 0.7, fill=S["card"], radius=0.1) for x, y in ((1.2, 2.3), (9.4, 2.9), (1.2, 4.6))]
for c, t_ in zip(cs, ("Корпус из алюминия", "Батарея 12 часов", "Вес 1,1 кг")):
    c.text_frame.text = t_
motion.callouts(s, tgt, cs)

s = d.slide("По клику по одному · click_reveal")
cards = [d.box(s, M + i * 4.1, TOP + 0.4, 3.8, 3.6, fill=S["card"], radius=0.1) for i in range(3)]
for c, t_ in zip(cards, ("Вариант А", "Вариант Б", "Вариант В")): c.text_frame.text = t_
motion.click_reveal(s, cards)

s = d.slide("Галочки по списку · checklist")
rows, ticks = [], []
for i, t_ in enumerate(("Договор подписан", "Команда назначена", "План согласован", "Доступы выданы")):
    y = TOP + 0.3 + i * 0.95
    rows.append(d.text(s, M + 0.9, y, 8, 0.7, t_, 22, S["ink"], anchor="m"))
    ticks.append(d.text(s, M, y, 0.7, 0.7, "✓", 28, S["accent"], bold=True, anchor="m"))
motion.checklist(s, rows, ticks)

s = d.slide("График по рядам · chart_by_series")
cd = CategoryChartData(); cd.categories = ["I кв.", "II кв.", "III кв.", "IV кв."]
cd.add_series("2024", (40, 44, 47, 52)); cd.add_series("2025", (48, 55, 60, 68))
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(M), Inches(TOP), Inches(W - 2 * M), Inches(BOTTOM - TOP), cd)
motion.chart_by_series(s, gf)

s = d.slide("Штамп «Согласовано» · stamp")
st = d.box(s, 4.9, 2.6, 3.5, 1.6, line=S["accent"], radius=0.1, lw=4)
d.text(s, 4.9, 2.6, 3.5, 1.6, "", 10)
st.text_frame.text = "СОГЛАСОВАНО"
st.rotation = -8
motion.stamp(s, st)

s = d.slide("Главная цифра · number_pop")
v = d.text(s, M, TOP, W - 2 * M, 3, "+27 %", 150, S["accent"], font=S["head"], align="c", anchor="m")
lab = d.text(s, M, 5.1, W - 2 * M, 0.8, "рост выручки за год", 24, S["muted"], align="c")
motion.number_pop(s, v, lab)

s = d.slide("Текущий пункт повестки · agenda_focus")
items = [d.text(s, M + 0.3, TOP + i * 0.9, 10, 0.7, f"{i + 1:02d}   {t_}", 24, S["ink"], anchor="m") for i, t_ in enumerate(("Итоги года", "Рынок", "Стратегия", "Бюджет", "Решения"))]
motion.agenda_focus(s, items, current=2, color=S["accent"])

s = d.slide("Метки на карту · pins_drop")
d.photo(s, M, TOP, W - 2 * M, BOTTOM - TOP, "Карта")
pins = [d.box(s, x, y, 0.45, 0.45, fill=S["accent"], shape=MSO_SHAPE.OVAL) for x, y in ((3, 3), (5.4, 4.2), (7.9, 2.9), (10.1, 4.6))]
motion.pins_drop(s, pins)

s = d.slide("Подсветка строки таблицы · highlight_row")
tb = s.shapes.add_table(5, 3, Inches(M), Inches(TOP), Inches(W - 2 * M), Inches(3.5)).table
for r, row in enumerate((("Показатель", "План", "Факт"), ("Выручка", "100", "108"), ("Маржа", "22 %", "24 %"), ("Клиенты", "1 200", "1 150"), ("NPS", "45", "52"))):
    for c, v_ in enumerate(row): tb.cell(r, c).text = v_
hl = d.box(s, M, TOP + 2.1, W - 2 * M, 0.7, fill=S["accent"], radius=0)
from lxml import etree
fill = hl._element.spPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill")[0]
etree.SubElement(fill, "{http://schemas.openxmlformats.org/drawingml/2006/main}alpha", val="25000")
motion.highlight_row(s, hl)

s = d.slide("Фокус на одном · spotlight")
cards = [d.box(s, M + i * 4.1, TOP + 0.4, 3.8, 3.6, fill=S["accent"] if i == 1 else S["card"], radius=0.1) for i in range(3)]
motion.spotlight(s, cards[1], [cards[0], cards[2]])

s = d.slide("Подмена А на Б · swap")
a = card(s, "Было: 6 часов")
b = d.box(s, 4.4, 2.5, 4.5, 2.4, fill=S["ink"], radius=0.12); b.text_frame.text = "Стало: 10 минут"
motion.swap(s, a, b)

out = d.save(ROOT / "animations/more-animations.pptx")
print(out, len(d.prs.slides._sldIdLst), "слайдов")
