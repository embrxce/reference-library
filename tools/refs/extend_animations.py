"""Дополняет animations/library.json эффектами и приёмами второй волны. Повторный запуск ничего не дублирует.

Эффекты собраны по тем же шаблонам XML, что и эффекты первой волны из файлов PowerPoint:
появление = видимость + animEffect, исчезновение = animEffect + скрытие в конце, путь = animMotion.
"""
import json, pathlib

ROOT = pathlib.Path(__file__).resolve().parents[2]
LIB = ROOT / "animations/library.json"
T = '<p:tgtEl><p:spTgt spid="SPID"/></p:tgtEl>'


def head(pid, cls, sub, extra=""):
    return f'<p:par><p:cTn presetID="{pid}" presetClass="{cls}" presetSubtype="{sub}"{extra} fill="hold" nodeType="NODETYPE"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'


TAIL = "</p:childTnLst></p:cTn></p:par>"
SHOW = f'<p:set><p:cBhvr><p:cTn dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>{T}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'


def hide(at):
    return f'<p:set><p:cBhvr><p:cTn dur="1" fill="hold"><p:stCondLst><p:cond delay="{at - 1}"/></p:stCondLst></p:cTn>{T}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="hidden"/></p:to></p:set>'


def filt(direction, f, dur):
    return f'<p:animEffect transition="{direction}" filter="{f}"><p:cBhvr><p:cTn dur="{dur}"/>{T}</p:cBhvr></p:animEffect>'


def entr(pid, sub, f, dur):
    return head(pid, "entr", sub) + SHOW + filt("in", f, dur) + TAIL


def exit_(pid, sub, f, dur):
    return head(pid, "exit", sub) + filt("out", f, dur) + hide(dur) + TAIL


def path(d, dur):
    return (head(0, "path", 0, ' accel="50000" decel="50000"') + f'<p:animMotion origin="layout" path="{d}" pathEditMode="relative" ptsTypes="">'
            f'<p:cBhvr><p:cTn dur="{dur}" fill="hold"/>{T}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>' + TAIL)


def color(attr, pid, val="C00000", stroke=False):
    on = (f'<p:set><p:cBhvr><p:cTn dur="500" fill="hold"/>{T}<p:attrNameLst><p:attrName>stroke.on</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="true"/></p:to></p:set>') if stroke else ""
    over = ' override="childStyle"' if attr == "style.color" else ""
    return (head(pid, "emph", 2) + f'<p:animClr clrSpc="{"hsl" if attr == "style.color" else "rgb"}" dir="cw"><p:cBhvr{over}><p:cTn dur="500" fill="hold"/>{T}'
            f'<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr><p:to><a:srgbClr val="{val}"/></p:to></p:animClr>' + on + TAIL)


def style_set(pid, attr, val):
    return (head(pid, "emph", 0) + f'<p:set><p:cBhvr override="childStyle"><p:cTn dur="indefinite"/>{T}<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst>'
            f'</p:cBhvr><p:to><p:strVal val="{val}"/></p:to></p:set>' + TAIL)


BLINK = (head(35, "emph", 0) + f'<p:anim calcmode="discrete" valueType="str"><p:cBhvr override="childStyle"><p:cTn dur="500"/>{T}'
         '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="hidden"/></p:val></p:tav>'
         '<p:tav tm="50000"><p:val><p:strVal val="visible"/></p:val></p:tav></p:tavLst></p:anim>' + TAIL)

FLOAT_OUT = (head(42, "exit", 0) + filt("out", "fade", 1000) +
             f'<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn dur="1000"/>{T}<p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr>'
             '<p:tavLst><p:tav tm="0"><p:val><p:strVal val="ppt_y"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="ppt_y-.1"/></p:val></p:tav></p:tavLst></p:anim>'
             + hide(1000) + TAIL)

DISAPPEAR = head(1, "exit", 0) + hide(1) + TAIL

E = lambda key, group, en, ru, biz, use, dur, preset, xml, options=None: dict(
    key=key, kind="effect", group=group, name_en=en, name_ru=ru, business=biz, use=use, dur_ms=dur, preset=preset, xml=xml, **({"options": options} if options else {}))
IN, OUT, EMPH, PATH = "Появление", "Исчезновение", "Выделение", "Путь перемещения"

NEW = [
    E("blinds_in", IN, "Blinds", "Жалюзи", 1, "Табличный слайд проявляется полосами: только для неформальных показов", 500, ["entr", 3, 10], entr(3, 10, "blinds(horizontal)", 500), "filter: blinds(horizontal) | blinds(vertical); subtype 10 | 5"),
    E("box_in", IN, "Box", "Прямоугольник", 2, "Рамка сходится к центру: фото, экран продукта", 500, ["entr", 4, 16], entr(4, 16, "box(in)", 500), "filter: box(in) | box(out); subtype 16 | 32"),
    E("checkerboard_in", IN, "Checkerboard", "Шахматная доска", 1, "Плитка проявляется клетками: бренд-слайды, коллажи", 500, ["entr", 5, 10], entr(5, 10, "checkerboard(across)", 500), "filter: checkerboard(across) | checkerboard(down)"),
    E("diamond_in", IN, "Diamond", "Ромб", 1, "Раскрытие ромбом из центра", 500, ["entr", 8, 16], entr(8, 16, "diamond(in)", 500)),
    E("plus_in", IN, "Plus", "Плюс", 1, "Раскрытие крестом: медицина, «плюс» к выгоде", 500, ["entr", 13, 16], entr(13, 16, "plus(in)", 500)),
    E("strips_in", IN, "Strips", "Диагональные полосы", 1, "Появление по диагонали из угла", 500, ["entr", 18, 12], entr(18, 12, "strips(downLeft)", 500), "filter: strips(downLeft|upLeft|downRight|upRight)"),
    E("wedge_in", IN, "Wedge", "Сектор", 2, "Кольцо, циферблат, сектор диаграммы раскрываются по кругу", 500, ["entr", 20, 0], entr(20, 0, "wedge", 500)),
    E("circle_in", IN, "Circle", "Круг", 2, "Фото или аватар раскрывается кругом из центра", 600, ["entr", 6, 32], entr(6, 32, "circle(out)", 600), "filter: circle(in) | circle(out)"),
    E("disappear", OUT, "Disappear", "Исчезновение", 3, "Мгновенно убрать подсказку или выноску по клику", 1, ["exit", 1, 0], DISAPPEAR),
    E("dissolve_out", OUT, "Dissolve Out", "Растворение", 1, "Объект рассыпается в точки", 500, ["exit", 9, 0], exit_(9, 0, "dissolve", 500)),
    E("blinds_out", OUT, "Blinds Out", "Жалюзи, выход", 1, "Пара к blinds_in", 500, ["exit", 3, 10], exit_(3, 10, "blinds(horizontal)", 500)),
    E("shape_out", OUT, "Box Out", "Прямоугольник, выход", 2, "Рамка схлопывается к центру", 500, ["exit", 4, 16], exit_(4, 16, "box(in)", 500)),
    E("circle_out", OUT, "Circle Out", "Круг, выход", 2, "Круг схлопывается: закрыть фото перед следующим", 500, ["exit", 6, 16], exit_(6, 16, "circle(in)", 500)),
    E("wheel_out", OUT, "Wheel Out", "Колесо, выход", 2, "Кольцо прогресса уходит по кругу", 500, ["exit", 21, 1], exit_(21, 1, "wheel(1)", 500)),
    E("split_out", OUT, "Split Out", "Сходящиеся створки", 2, "Карточка уходит, сходясь к центру", 500, ["exit", 16, 21], exit_(16, 21, "barn(inVertical)", 500)),
    E("random_bars_out", OUT, "Random Bars Out", "Случайные полосы, выход", 1, "Пара к random_bars_in", 500, ["exit", 14, 10], exit_(14, 10, "randombar(horizontal)", 500)),
    E("checkerboard_out", OUT, "Checkerboard Out", "Шахматная доска, выход", 1, "Пара к checkerboard_in", 500, ["exit", 5, 10], exit_(5, 10, "checkerboard(across)", 500)),
    E("float_out", OUT, "Float Out", "Уплывание", 3, "Карточка мягко уходит вверх: освободить место следующей", 1000, ["exit", 42, 0], FLOAT_OUT),
    E("font_color", EMPH, "Font Color", "Цвет текста", 3, "Перекрасить слово или цифру в акцент, когда о ней говорите", 500, ["emph", 3, 2], color("style.color", 3), "color=\"HEX\" в Timeline.add"),
    E("line_color", EMPH, "Line Color", "Цвет линии", 3, "Подсветить контур карточки или линию маршрута", 500, ["emph", 7, 2], color("stroke.color", 7, stroke=True), "color=\"HEX\" в Timeline.add"),
    E("underline", EMPH, "Underline", "Подчёркивание", 2, "Подчеркнуть ключевую фразу в абзаце", 1, ["emph", 18, 0], style_set(18, "style.textDecorationUnderline", "true")),
    E("bold_reveal", EMPH, "Bold Reveal", "Полужирный", 2, "Сделать пункт списка полужирным, когда до него дошли", 1, ["emph", 15, 0], style_set(15, "style.fontWeight", "bold")),
    E("blink", EMPH, "Blink", "Мигание", 1, "Короткое мигание: индикатор, статус «онлайн»", 500, ["emph", 35, 0], BLINK),
    E("path_down", PATH, "Lines: Down", "Линия вниз", 3, "Опустить карточку на место в колонке", 1500, ["path", 0, 0], path("M 0 0 L 0 0.25 E", 1500)),
    E("path_left", PATH, "Lines: Left", "Линия влево", 3, "Вернуть объект к началу шкалы", 1500, ["path", 0, 0], path("M 0 0 L -0.25 0 E", 1500)),
    E("path_diagonal", PATH, "Diagonal Down Right", "Диагональ вниз вправо", 2, "Перенос из одного квадранта матрицы в другой", 1500, ["path", 0, 0], path("M 0 0 L 0.25 0.33 E", 1500)),
    E("path_zigzag", PATH, "Zigzag", "Зигзаг", 1, "Непрямой путь: «так было раньше»", 2000, ["path", 0, 0], path("M 0 0 L 0.06 0.08 L 0.12 0 L 0.18 0.08 L 0.24 0 E", 2000)),
    E("path_wave", PATH, "Sine Wave", "Волна", 1, "Мягкое движение по волне: звук, сигнал", 2000, ["path", 0, 0], path("M 0 0 C 0.04 -0.08 0.08 -0.08 0.12 0 C 0.16 0.08 0.2 0.08 0.24 0 E", 2000)),
    E("path_bounce", PATH, "Bounce Right", "Прыжки вправо", 1, "Шарик скачет по шагам шкалы", 2000, ["path", 0, 0], path("M 0 0 C 0.03 -0.15 0.07 -0.15 0.1 0 C 0.12 -0.08 0.16 -0.08 0.18 0 C 0.19 -0.03 0.23 -0.03 0.24 0 E", 2000)),
    E("path_loop", PATH, "Loop de Loop", "Петля", 1, "Петля и выход вправо: «пошли на второй круг»", 2500, ["path", 0, 0], path("M 0 0 C 0.1 0 0.15 -0.15 0.08 -0.18 C 0 -0.2 -0.02 -0.05 0.1 0 L 0.25 0 E", 2500)),
]

R = lambda key, en, ru, biz, use, how: dict(key=key, kind="recipe", group="Готовый приём", name_en=en, name_ru=ru, business=biz, use=use, how=how)
NEW += [
    R("progress_bar", "Progress bar fill", "Полоса прогресса", 3, "Заливка полосы растёт слева направо до нужной доли, подпись появляется в конце", "motion.progress_bar(slide, fill_shape, label=label_box)"),
    R("stagger_grid", "Grid wave", "Волна по сетке", 3, "Плитки 3×3 появляются диагональной волной от левого верхнего угла", "motion.stagger_grid(slide, tiles, cols=3)"),
    R("build_diagram", "Diagram build", "Схема собирается", 3, "Узел, стрелка, следующий узел: схема строится в порядке рассказа", "motion.build_diagram(slide, nodes, links)"),
    R("callouts", "Callouts after object", "Выноски вокруг объекта", 3, "Сначала объект, затем выноски по одной с шагом 0,25 с", "motion.callouts(slide, target, [c1, c2, c3])"),
    R("click_reveal", "Reveal on click", "По клику по одному", 3, "Каждый блок по клику: вы держите темп обсуждения", "motion.click_reveal(slide, shapes, \"fade_in\")"),
    R("checklist", "Checklist ticks", "Галочки по списку", 3, "Строка, затем её галочка; по клику на каждую строку", "motion.checklist(slide, rows, ticks)"),
    R("chart_by_series", "Chart by series", "График по рядам", 3, "Сначала прошлый год, по клику текущий: сравнение в два шага", "motion.chart_by_series(slide, graphic_frame)"),
    R("stamp", "Approval stamp", "Штамп «Согласовано»", 2, "Штамп резко появляется и чуть покачивается: решение принято", "motion.stamp(slide, stamp_shape)"),
    R("number_pop", "KPI pop", "Главная цифра", 3, "Цифра увеличивается из точки, подпись проявляется, цифра один раз пульсирует", "motion.number_pop(slide, value_box, label_box)"),
    R("agenda_focus", "Agenda focus", "Текущий пункт повестки", 3, "Все пункты гаснут до 25 %, текущий остаётся ярким и перекрашивается в акцент", "motion.agenda_focus(slide, items, current=2, color=\"1F4FFF\")"),
    R("pins_drop", "Map pins drop", "Метки на карту", 2, "Метки городов падают сверху одна за другой", "motion.pins_drop(slide, pins)"),
    R("highlight_row", "Table row highlight", "Подсветка строки таблицы", 3, "Полупрозрачная плашка поверх строки вытягивается слева по клику", "motion.highlight_row(slide, highlight_box)"),
]

if __name__ == "__main__":
    lib = json.loads(LIB.read_text("utf8"))
    have = {e["key"] for e in lib}
    n = max(e["n"] for e in lib)
    added = []
    for e in NEW:
        if e["key"] in have: continue
        n += 1
        lib.append({"n": n, **e})
        added.append(e["key"])
    # порядок: переходы, эффекты, приёмы; внутри по n
    order = {"transition": 0, "effect": 1, "recipe": 2}
    lib.sort(key=lambda e: (order[e["kind"]], e["n"]))
    LIB.write_text(json.dumps(lib, ensure_ascii=False, indent=1) + "\n", "utf8")
    print(f"Добавлено {len(added)}, всего {len(lib)}")
