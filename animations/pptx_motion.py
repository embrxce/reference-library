"""Нативные анимации и переходы PowerPoint для python-pptx.

python-pptx сам анимации не умеет. Этот модуль вставляет готовый XML из library.json
(эффекты взяты из файлов, сохранённых PowerPoint) и собирает правильный <p:timing>.

    import pptx_motion as motion
    motion.transition(slide, "morph")
    t = motion.Timeline(slide)
    t.add(title, "fade_in", "after")                # сразу после перехода
    t.add(card, "float_in", "with", delay=0.2)      # вместе с предыдущим, +0,2 с
    t.add(total, "zoom_in", "click")                # по клику
    t.add(card, "fly_in", variant="from-left")      # направление: поле variants в library.json
    t.save()
    motion.transition(slide, "push", variant="left")

Timeline на слайд один: save() заменяет прежний <p:timing>.
"""
import copy, json, pathlib
from lxml import etree

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
EXT = {"p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
       "p15": "http://schemas.microsoft.com/office/powerpoint/2012/main",
       "p159": "http://schemas.microsoft.com/office/powerpoint/2015/09/main"}
NS = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:mc="{MC}" ' + " ".join(f'xmlns:{k}="{v}"' for k, v in EXT.items())
LIB = {e["key"]: e for e in json.loads(pathlib.Path(__file__).with_name("library.json").read_text("utf8"))}


def _q(tag):
    return f"{{{P}}}{tag}"


def _parse(xml):
    root = etree.fromstring(f"<root {NS}>{xml}</root>")
    return root[0]


def _place(slide, node, tag):
    """Ставит transition/timing на своё место в <p:sld>: cSld, clrMapOvr, transition, timing, extLst."""
    sld = slide._element
    for old in list(sld):
        names = {etree.QName(x).localname for x in old.iter() if isinstance(x.tag, str)}
        if old.tag == _q(tag) or (tag == "transition" and old.tag == f"{{{MC}}}AlternateContent" and "transition" in names):
            sld.remove(old)
    after = ["cSld", "clrMapOvr"] + (["transition", "AlternateContent"] if tag == "timing" else [])
    pos = max(i for i, c in enumerate(sld) if etree.QName(c).localname in after) + 1
    sld.insert(pos, node)
    etree.cleanup_namespaces(node)


def variant_xml(key, variant):
    """XML эффекта или перехода в нужном направлении: variant из поля variants библиотеки."""
    e = LIB[key]
    if variant is None: return e["xml"]
    if variant not in e.get("variants", {}):
        raise KeyError(f"{key}: нет варианта {variant!r}; есть: {', '.join(e.get('variants', {})) or 'только основной'}")
    return e["variants"][variant]


def transition(slide, key, dur=None, xml=None, advance_after=None, variant=None):
    """Переход НА этот слайд. dur в секундах; variant: направление из поля variants (push: left right up down…);
    xml: свой вариант целиком; advance_after: автосмена, с."""
    e = LIB[key]
    ms = int(dur * 1000) if dur else e["dur_ms"]
    spd = "fast" if ms <= 500 else "med" if ms <= 1000 else "slow"
    adv = f' advTm="{int(advance_after * 1000)}"' if advance_after is not None else ""
    body, req = xml or variant_xml(key, variant), e["requires"]
    old = body if body.startswith("<p:") else "<p:fade/>"          # то, что увидит старый PowerPoint
    node = _parse(f'<mc:AlternateContent><mc:Choice Requires="{req}">'
                  f'<p:transition spd="{spd}" p14:dur="{ms}"{adv}>{body}</p:transition></mc:Choice>'
                  f'<mc:Fallback><p:transition spd="{spd}"{adv}>{old}</p:transition></mc:Fallback></mc:AlternateContent>')
    _place(slide, node, "transition")


class Timeline:
    def __init__(self, slide):
        self.slide, self.steps, self.builds, self.groups = slide, [], [], {}

    def add(self, shape, key=None, trigger="after", delay=0.0, dur=None, repeat=None, reverse=False,
            color=None, scale=None, path=None, subtype=None, letters=None, words=None,
            paragraph=None, chart=None, xml=None, variant=None):
        """Эффект key для фигуры.
        trigger: click | with | after.  delay, dur: секунды.  repeat: число или "indefinite".
        variant: направление из поля variants (fly_in: from-left…, wipe_in: from-bottom…, split_in: vertical-in…).
        color: HEX для эффектов цвета (fill_color, font_color, object_color, brush_color…).  scale: 1.2 = 120 % для grow_shrink.
        path: строка пути для path_*.  letters / words: шаг в секундах между буквами / словами.
        paragraph: номер абзаца.  chart: ("gridLegend",) | ("category", n) | ("series", n).
        xml: свой XML эффекта целиком (subtype оставлен для совместимости и ничего не делает)."""
        node = _parse(xml or variant_xml(key, variant))
        ctn = node.find(_q("cTn"))
        ctn.set("nodeType", {"click": "clickEffect", "with": "withEffect", "after": "afterEffect"}[trigger])
        ctn.find(_q("stCondLst"))[0].set("delay", str(int(delay * 1000)))
        if dur:
            self._scale(ctn, int(dur * 1000))
        if repeat:
            ctn.set("repeatCount", "indefinite" if repeat == "indefinite" else str(int(repeat * 1000)))
        if reverse:
            ctn.set("autoRev", "1")
        if color:
            for holder in [*ctn.iter(_q("to")), *ctn.iter(_q("tav"))]:
                for c in list(holder.iter(f"{{{A}}}srgbClr", f"{{{A}}}schemeClr")):
                    c.getparent().replace(c, _parse(f'<a:srgbClr val="{color}"/>'))
        if scale:
            for by in ctn.iter(_q("by")):
                if by.get("x"):
                    by.set("x", str(int(scale * 100000))), by.set("y", str(int(scale * 100000)))
        if path:
            for m in ctn.iter(_q("animMotion")):
                m.set("path", path)
        step = letters or words
        if step:
            for old in ctn.findall(_q("iterate")):
                ctn.remove(old)
            it = _parse(f'<p:iterate type="{"lt" if letters else "wd"}"><p:tmAbs val="{int(step * 1000)}"/></p:iterate>')
            ctn.insert(list(ctn).index(ctn.find(_q("stCondLst"))) + 1, it)
        for tgt in ctn.iter(_q("spTgt")):
            tgt.set("spid", str(shape.shape_id))
            if paragraph is not None:
                tgt.append(_parse(f'<p:txEl><p:pRg st="{paragraph}" end="{paragraph}"/></p:txEl>'))
            if chart:
                s, c = {"gridLegend": (-3, -3), "category": (-4, chart[-1]), "series": (chart[-1], -4)}[chart[0]]
                tgt.append(_parse(f'<p:graphicEl><a:chart seriesIdx="{s}" categoryIdx="{c}" bldStep="{chart[0]}"/></p:graphicEl>'))
        self._build(shape, ctn, paragraph, chart)
        self.steps.append((trigger, node, delay * 1000 + self._length(ctn, shape, step)))
        return self

    @staticmethod
    def _scale(ctn, ms):
        """Растягивает эффект до ms: длительности и задержки всех частей, в том числе скрытие в конце выхода."""
        kids = [c for c in ctn.iter(_q("cTn")) if c is not ctn]
        timed = [c for c in kids if (c.get("dur") or "").isdigit() and int(c.get("dur")) > 1]
        delay = lambda c: sum(int(x.get("delay") or 0) for x in c.iterfind(f"{_q('stCondLst')}/{_q('cond')}") if (x.get("delay") or "0").isdigit())
        total = max([int(c.get("dur")) + delay(c) for c in timed] or [0])
        if not total: return
        for c in kids:
            if c in timed: c.set("dur", str(max(1, round(int(c.get("dur")) * ms / total))))
            for x in c.iterfind(f"{_q('stCondLst')}/{_q('cond')}"):
                if (x.get("delay") or "0").isdigit(): x.set("delay", str(round(int(x.get("delay") or 0) * ms / total)))

    @staticmethod
    def _length(ctn, shape, step):
        end = 0
        for c in ctn.iter(_q("cTn")):
            d = c.get("dur") or ""
            if c is not ctn and d.isdigit():
                st = sum(int(x.get("delay") or 0) for x in c.iterfind(f"{_q('stCondLst')}/{_q('cond')}"))
                end = max(end, st + int(d) * (2 if c.get("autoRev") == "1" else 1))
        if step and getattr(shape, "has_text_frame", False):
            t = shape.text_frame.text
            end += int(step * 1000) * max(0, (len(t) if ctn.find(_q("iterate")).get("type") == "lt" else len(t.split())) - 1)
        return end

    def _build(self, shape, ctn, paragraph, chart):
        """grpId и bldLst: PowerPoint ждёт их для фигур с текстом и для графиков, но не для картинок и групп."""
        tag, sid = etree.QName(shape._element).localname, shape.shape_id
        if tag == "sp":
            kind = "p" if paragraph is not None else None
            if kind and (sid, "p") in self.groups:
                gid = self.groups[(sid, "p")]
            else:
                gid = sum(1 for s, _ in self.groups if s == sid)
                self.groups[(sid, "p" if kind else f"g{gid}")] = gid
                filled = shape._element.spPr.find(f"{{{A}}}noFill") is None and shape._element.find(f".//{_q('cNvSpPr')}").get("txBox") != "1"
                self.builds.append(f'<p:bldP spid="{sid}" grpId="{gid}"' + (' build="p"' if kind else ' animBg="1"' if filled else "") + "/>")
            ctn.set("grpId", str(gid))
        elif tag == "graphicFrame" and getattr(shape, "has_chart", False):
            if (sid, "c") not in self.groups:
                self.groups[(sid, "c")] = 0
                how = f'<p:bldSub><a:bldChart bld="{self._chart_mode}"/></p:bldSub>' if chart else "<p:bldAsOne/>"
                self.builds.append(f'<p:bldGraphic spid="{sid}" grpId="0">{how}</p:bldGraphic>')
            ctn.set("grpId", "0")

    _chart_mode = "category"

    def save(self):
        clicks = []                                                # [[(offset, [effects])]]
        for trigger, node, length in self.steps:
            if trigger == "click" or not clicks:
                clicks.append({"auto": trigger != "click", "subs": [[0, [node], length]]})
            elif trigger == "with":
                sub = clicks[-1]["subs"][-1]
                sub[1].append(node); sub[2] = max(sub[2], length)
            else:
                off, _, ln = clicks[-1]["subs"][-1]
                clicks[-1]["subs"].append([off + int(ln), [node], length])
        ids = iter(range(1, 100000))
        ctn = lambda attrs, inner: f'<p:cTn id="0" {attrs}>{inner}</p:cTn>'
        out = []
        for c in clicks:
            subs = "".join(f'<p:par>{ctn("fill=%shold%s" % (chr(34), chr(34)), f"<p:stCondLst><p:cond delay={chr(34)}{off}{chr(34)}/></p:stCondLst><p:childTnLst>" + "".join(etree.tostring(n, encoding="unicode") for n in ns) + "</p:childTnLst>")}</p:par>' for off, ns, _ in c["subs"])
            auto = '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' if c["auto"] else ""
            out.append(f'<p:par><p:cTn id="0" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>{auto}</p:stCondLst><p:childTnLst>{subs}</p:childTnLst></p:cTn></p:par>')
        bld = f"<p:bldLst>{''.join(self.builds)}</p:bldLst>" if self.builds else ""
        timing = _parse('<p:timing><p:tnLst><p:par><p:cTn id="0" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
                        '<p:seq concurrent="1" nextAc="seek"><p:cTn id="0" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
                        + "".join(out) +
                        '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
                        '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
                        f'</p:childTnLst></p:cTn></p:par></p:tnLst>{bld}</p:timing>')
        for c in timing.iter(_q("cTn")):
            attrs = dict(c.attrib); attrs.pop("id", None)
            for k in list(c.attrib): del c.attrib[k]
            c.set("id", str(next(ids)))
            for k, v in attrs.items(): c.set(k, v)
        _place(self.slide, timing, "timing")


# ---------- готовые приёмы ----------
def cascade(slide, shapes, effect="float_in", step=0.12, dur=0.5, timeline=None):
    """Карточки одна за другой. Возвращает Timeline (save() уже вызван, если timeline не передан)."""
    t = timeline or Timeline(slide)
    for i, s in enumerate(shapes):
        t.add(s, effect, "with" if i else "after", delay=i * step, dur=dur)
    if not timeline: t.save()
    return t


def typewriter(slide, box, per_char=0.045, trigger="after"):
    t = Timeline(slide); t.add(box, "appear", trigger, letters=per_char); t.save(); return t


def by_words(slide, box, per_word=0.14, trigger="after"):
    t = Timeline(slide); t.add(box, "fade_in", trigger, words=per_word, dur=0.4); t.save(); return t


def by_paragraph(slide, box, effect="wipe_in", dur=0.4, trigger="click"):
    t = Timeline(slide)
    for i, p in enumerate(box.text_frame.paragraphs):
        if p.text.strip(): t.add(box, effect, trigger, dur=dur, paragraph=i)
    t.save(); return t


def chart_by_category(slide, frame, dur=0.35, trigger="after"):
    """Сначала оси и сетка, затем столбцы по категориям снизу вверх."""
    t = Timeline(slide)
    t.add(frame, "fade_in", trigger, dur=0.4, chart=("gridLegend",))
    for i in range(len(list(frame.chart.plots[0].categories))):
        t.add(frame, "wipe_in", "after", dur=dur, chart=("category", i), variant="from-bottom")
    t.save(); return t


def ken_burns(slide, picture, scale=1.10, seconds=8):
    t = Timeline(slide); t.add(picture, "grow_shrink", "after", dur=seconds, scale=scale, reverse=True); t.save(); return t


# ---------- приёмы второй волны ----------
def _xml(key, **swap):
    x = LIB[key]["xml"]
    for a, b in swap.items(): x = x.replace(a, b)
    return x


def progress_bar(slide, fill, label=None, dur=1.2, trigger="after"):
    """Заливка полосы растёт слева направо; подпись (если есть) проявляется в конце."""
    t = Timeline(slide); t.add(fill, "wipe_in", trigger, dur=dur)
    if label is not None: t.add(label, "fade_in", "after", dur=0.3)
    t.save(); return t


def stagger_grid(slide, tiles, cols=3, effect="zoom_in", step=0.08, dur=0.4, trigger="after"):
    """Плитки в порядке чтения; задержка = (строка + столбец) × step: волна по диагонали."""
    t = Timeline(slide)
    for i, s in enumerate(tiles):
        r, c = divmod(i, cols)
        t.add(s, effect, trigger if i == 0 else "with", delay=(r + c) * step, dur=dur)
    t.save(); return t


def build_diagram(slide, nodes, links=(), step=0.25, trigger="after"):
    """Узел 1, связь 1, узел 2, связь 2…: len(links) = len(nodes) - 1 или 0."""
    t = Timeline(slide)
    for i, n in enumerate(nodes):
        t.add(n, "zoom_in", trigger if i == 0 else "after", dur=step + 0.1)
        if i < len(links): t.add(links[i], "wipe_in", "after", dur=step)
    t.save(); return t


def callouts(slide, target, items, step=0.25, trigger="after"):
    t = Timeline(slide); t.add(target, "fade_in", trigger, dur=0.5)
    for i, c in enumerate(items): t.add(c, "zoom_in", "with", delay=0.5 + i * step, dur=0.35)
    t.save(); return t


def click_reveal(slide, shapes, effect="fade_in", dur=0.4):
    t = Timeline(slide)
    for s in shapes: t.add(s, effect, "click", dur=dur)
    t.save(); return t


def checklist(slide, rows, ticks, dur=0.3):
    """По клику: строка, сразу за ней её галочка."""
    t = Timeline(slide)
    for r, k in zip(rows, ticks):
        t.add(r, "fade_in", "click", dur=dur); t.add(k, "zoom_in", "after", dur=0.25)
    t.save(); return t


def chart_by_series(slide, frame, trigger="after"):
    """Оси, затем каждый ряд по клику: «прошлый год» → «этот год»."""
    t = Timeline(slide)
    t._chart_mode = "series"
    t.add(frame, "fade_in", trigger, dur=0.4, chart=("gridLegend",))
    for i in range(len(list(frame.chart.plots[0].series))):
        t.add(frame, "wipe_in", "click" if i else "after", dur=0.5, chart=("series", i), variant="from-bottom")
    t.save(); return t


def stamp(slide, shape, trigger="click"):
    t = Timeline(slide); t.add(shape, "zoom_in", trigger, dur=0.25); t.add(shape, "teeter", "after", dur=0.4); t.save(); return t


def number_pop(slide, value, label=None, trigger="after"):
    t = Timeline(slide); t.add(value, "zoom_in", trigger, dur=0.5)
    if label is not None: t.add(label, "fade_in", "with", delay=0.3, dur=0.4)
    t.add(value, "pulse", "after", dur=0.5); t.save(); return t


def agenda_focus(slide, items, current, color=None, trigger="after"):
    """items: пункты повестки; current: номер текущего с нуля. Остальные гаснут, текущий перекрашивается."""
    t = Timeline(slide)
    first = True
    for i, s in enumerate(items):
        if i == current: continue
        t.add(s, "transparency", trigger if first else "with", dur=0.4); first = False
    if color: t.add(items[current], "font_color", "with", color=color)
    t.save(); return t


def pins_drop(slide, pins, step=0.15, trigger="after"):
    t = Timeline(slide)
    for i, p in enumerate(pins): t.add(p, "fly_in", trigger if i == 0 else "with", delay=i * step, dur=0.45, variant="from-top")
    t.save(); return t


def highlight_row(slide, box, trigger="click"):
    t = Timeline(slide); t.add(box, "wipe_in", trigger, dur=0.45); t.save(); return t


def spotlight(slide, focus, others, scale=1.08, trigger="click"):
    t = Timeline(slide)
    for i, s in enumerate(others): t.add(s, "transparency", trigger if i == 0 else "with")
    t.add(focus, "grow_shrink", "with" if others else trigger, scale=scale, dur=0.5)
    t.save(); return t


def swap(slide, old, new, trigger="click"):
    t = Timeline(slide); t.add(old, "fade_out", trigger, dur=0.4); t.add(new, "float_in", "with", delay=0.2, dur=0.5); t.save(); return t


def loop_pulse(slide, shape):
    t = Timeline(slide); t.add(shape, "pulse", "after", repeat="indefinite"); t.save(); return t


# ---------- приёмы для управленческих презентаций ----------
def dim_previous(slide, items, effect="fade_in", dur=0.4):
    """По клику новый пункт; предыдущий светлеет. Так ведут разговор консультанты: в фокусе всегда один тезис."""
    t = Timeline(slide)
    for i, s in enumerate(items):
        t.add(s, effect, "click", dur=dur)
        if i: t.add(items[i - 1], "lighten", "with", dur=dur)
    t.save(); return t


def waterfall(slide, bars, negative=(), step=0.12, dur=0.35, trigger="after"):
    """Мост «было → стало»: столбики слева направо; рост вытягивается снизу, снижение сверху (negative: номера с нуля)."""
    t = Timeline(slide)
    for i, b in enumerate(bars):
        t.add(b, "wipe_in", trigger if i == 0 else "after", dur=dur, variant="from-top" if i in negative else "from-bottom")
    t.save(); return t


def draw_line(slide, line, direction="from-left", dur=0.5, trigger="click"):
    """Линия, подчёркивание или зачёркивание прорисовывается: «вот этот срок», «эта статья расходов уходит»."""
    t = Timeline(slide); t.add(line, "wipe_in", trigger, dur=dur, variant=direction); t.save(); return t


def stack_build(slide, layers, step=0.15, dur=0.45, trigger="after"):
    """Слои архитектуры или пирамиды ложатся снизу вверх: layers в порядке снизу вверх."""
    t = Timeline(slide)
    for i, s in enumerate(layers): t.add(s, "float_in", trigger if i == 0 else "with", delay=i * step, dur=dur)
    t.save(); return t


def before_after(slide, before, after, trigger="click"):
    """«Было» темнеет, «стало» въезжает справа: слайд «что изменилось»."""
    t = Timeline(slide)
    t.add(before, "darken", trigger, dur=0.4)
    t.add(after, "peek_in", "with", delay=0.15, dur=0.5, variant="from-right")
    t.save(); return t


def matrix_reveal(slide, axes, quadrants, trigger="click"):
    """Сначала оси матрицы 2×2, затем квадранты по клику в порядке рассказа."""
    t = Timeline(slide)
    for i, a in enumerate(axes): t.add(a, "wipe_in", "after" if i == 0 else "with", dur=0.4, variant="from-left" if i == 0 else "from-bottom")
    for q in quadrants: t.add(q, "fade_in", trigger, dur=0.4)
    t.save(); return t
