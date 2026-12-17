"""Витрины пресетов: открыть в PowerPoint и нажать F5.

    python tools/refs/make_preset_showcase.py

animations/all-presets.pptx       все эффекты библиотеки: слайд на эффект; у эффектов с направлениями все варианты на одном слайде
animations/transition-variants.pptx  все варианты переходов: слайд на вариант
"""
import json, pathlib, sys
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

ROOT = pathlib.Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "animations"))
import pptx_motion as motion

LIB = json.loads((ROOT / "animations/library.json").read_text("utf8"))
INK, MUTED, LINE, ACCENT, SOFT = (RGBColor.from_string(c) for c in ("111827", "6B7280", "D9DEE7", "1F4FFF", "E8EEFF"))
GROUPS = ["Появление", "Выделение", "Исчезновение", "Путь перемещения"]
W, H = Inches(13.333), Inches(7.5)


def text(slide, x, y, w, h, s, size, color=INK, bold=False, font="Onest", align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run(); r.text = s
    r.font.size, r.font.bold, r.font.name, r.font.color.rgb = Pt(size), bold, font, color
    return tb


def card(slide, x, y, w, h, label, size=20, shape=MSO_SHAPE.ROUNDED_RECTANGLE):
    sh = slide.shapes.add_shape(shape, x, y, w, h)
    sh.fill.solid(); sh.fill.fore_color.rgb = ACCENT; sh.line.fill.background()
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE: sh.adjustments[0] = 0.08
    tf = sh.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = label
    r.font.size, r.font.bold, r.font.name, r.font.color.rgb = Pt(size), True, "Onest", RGBColor(255, 255, 255)
    return sh


def header(slide, e, n, total, extra=""):
    text(slide, Inches(0.6), Inches(0.45), Inches(9), Inches(0.35), f"{e['group']} · {n}/{total}", 12, MUTED)
    text(slide, Inches(0.6), Inches(0.8), Inches(10.5), Inches(0.7), f"{e['name_ru']}", 30, INK, True)
    text(slide, Inches(0.6), Inches(1.5), Inches(12), Inches(0.4), f"{e['key']}{extra}   ·   {e['name_en']}   ·   PowerPoint presetID {e['preset'][1]}", 14, ACCENT, font="IBM Plex Mono")
    text(slide, Inches(0.6), Inches(6.55), Inches(10), Inches(0.5), e["use"], 14, MUTED)
    dots = "●" * e["business"] + "○" * (3 - e["business"])
    text(slide, Inches(10.9), Inches(0.45), Inches(1.8), Inches(0.35), f"деловой {dots}", 12, MUTED, align=PP_ALIGN.RIGHT)
    rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(2.05), Inches(12.13), Emu(9525))
    rule.fill.solid(); rule.fill.fore_color.rgb = LINE; rule.line.fill.background()


def effect_slide(prs, e, n, total):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    variants = e.get("variants") or {}
    cls = e["preset"][0]
    header(s, e, n, total, f"  variant=…" if variants else "")
    t = motion.Timeline(s)
    if cls == "path":
        start = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(3.4), Inches(3.4), Inches(0.12), Inches(0.12))
        start.fill.solid(); start.fill.fore_color.rgb = LINE; start.line.fill.background()
        dot = card(s, Inches(3.0), Inches(3.0), Inches(0.9), Inches(0.9), "", shape=MSO_SHAPE.OVAL)
        t.add(dot, e["key"], "after", delay=0.3)
        t.add(dot, e["key"], "click")
    elif not variants:
        box = card(s, Inches(4.67), Inches(3.05), Inches(4.0), Inches(2.0), "Выручка +23 %", 28)
        t.add(box, e["key"], "after", delay=0.4)
        if cls == "exit":                      # по клику фигура возвращается и уходит ещё раз
            t.add(box, "appear", "click"); t.add(box, e["key"], "after", delay=0.4)
        else:
            t.add(box, e["key"], "click")
    else:
        names = list(variants)
        cols = 4 if len(names) > 3 else len(names)
        rows = (len(names) + cols - 1) // cols
        cw, ch, gx, gy = Inches(2.7), Inches(1.45 if rows > 1 else 2.0), Inches(0.35), Inches(0.35)
        x0 = (W - (cw * cols + gx * (cols - 1))) // 2
        y0 = Inches(2.45) + (Inches(4.0) - (ch * rows + gy * (rows - 1))) // 2
        for i, name in enumerate(names):
            r, c = divmod(i, cols)
            box = card(s, x0 + (cw + gx) * c, y0 + (ch + gy) * r, cw, ch, name, 16)
            t.add(box, e["key"], "after", delay=0.4 if i == 0 else 0.15, variant=name)
    t.save()
    motion.transition(s, "fade", dur=0.4)
    return s


def transition_slides(prs):
    trans = [e for e in LIB if e["kind"] == "transition"]
    total = sum(max(1, len(e.get("variants", {}))) for e in trans)
    n = 0
    for e in trans:
        for name in (e.get("variants") or {None: None}):
            n += 1
            s = prs.slides.add_slide(prs.slide_layouts[6])
            bg = s.background.fill; bg.solid(); bg.fore_color.rgb = SOFT if n % 2 else RGBColor(255, 255, 255)
            text(s, Inches(0.6), Inches(0.45), Inches(9), Inches(0.35), f"{e['group']} · {n}/{total}", 12, MUTED)
            text(s, Inches(0.6), Inches(2.3), Inches(12), Inches(1.2), e["name_ru"], 54, INK, True)
            text(s, Inches(0.6), Inches(3.6), Inches(12), Inches(0.6),
                 f'motion.transition(slide, "{e["key"]}"' + (f', variant="{name}")' if name else ")"), 20, ACCENT, font="IBM Plex Mono")
            text(s, Inches(0.6), Inches(4.4), Inches(12), Inches(0.5), f"{e['name_en']}   ·   {e['use']}", 16, MUTED)
            text(s, Inches(0.6), Inches(6.6), Inches(12), Inches(0.4), "Нужен PowerPoint 2010+; morph: 2019 или Microsoft 365", 11, MUTED)
            motion.transition(s, e["key"], variant=name)


def cover(prs, title, sub):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    text(s, Inches(0.6), Inches(2.4), Inches(12), Inches(1.4), title, 48, INK, True)
    text(s, Inches(0.6), Inches(3.9), Inches(12), Inches(1.2), sub, 18, MUTED)
    return s


def new_prs():
    prs = Presentation(); prs.slide_width, prs.slide_height = W, H
    return prs


def save(prs, out):
    """Без p:style у фигур: иначе тема добавляет тень и рамку."""
    for slide in prs.slides:
        for st in slide._element.findall(".//{http://schemas.openxmlformats.org/presentationml/2006/main}style"):
            st.getparent().remove(st)
    prs.save(out); print(out, len(prs.slides._sldIdLst))


def main():
    fx = [e for g in GROUPS for e in LIB if e["kind"] == "effect" and e["group"] == g]
    prs = new_prs()
    cover(prs, "Все эффекты анимации PowerPoint", f"{len(fx)} эффектов: появление, выделение, исчезновение, пути. "
          "На слайде эффект играет сам, по клику ещё раз. Где есть направления, показаны все варианты: имя на карточке = variant.\n"
          "Ключи и XML: animations/library.json. Вставка: motion.Timeline(slide).add(shape, key, variant=…)")
    for i, e in enumerate(fx, 1): effect_slide(prs, e, i, len(fx))
    save(prs, ROOT / "animations/all-presets.pptx")
    prs = new_prs()
    cover(prs, "Все варианты переходов", "Слайд на вариант. Имя варианта = параметр variant в motion.transition.")
    transition_slides(prs)
    save(prs, ROOT / "animations/transition-variants.pptx")


if __name__ == "__main__":
    main()
