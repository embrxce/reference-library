"""Все стандартные пресеты анимации PowerPoint в animations/library.json.

Откуда XML. В LibreOffice есть описание всех пресетов PowerPoint (sd/xml/effects.xml, MPL 2.0) с теми же
номерами presetID и presetSubtype. Скрипт ставит каждый пресет на отдельный слайд ODP, просит LibreOffice
сохранить файл как .pptx и забирает из него готовый <p:par>. Потом приводит XML к тому виду, в каком его
пишет сам PowerPoint, и дописывает в библиотеку:

* новые эффекты появления, выделения, исчезновения и пути перемещения;
* варианты направлений (поле variants) к эффектам, которые уже были в библиотеке;
* варианты к переходам и два старых перехода (strips, newsflash).

    python tools/refs/import_lo_presets.py build [ПАПКА]  # effects.xml → ODP → PPTX → ПАПКА/extracted.json (нужен soffice)
    python tools/refs/import_lo_presets.py merge [ПАПКА]  # ПАПКА/extracted.json → animations/library.json

ПАПКА по умолчанию: lo-presets во временном каталоге системы. Перенесённые определения пресетов
остаются под MPL-2.0 (https://mozilla.org/MPL/2.0/), источник указан в SOURCES.md.

Повторный merge ничего не дублирует. Эффекты, которые сняты из файлов PowerPoint, не заменяются:
к ним только добавляются направления.
"""
import copy, json, pathlib, re, subprocess, sys, tempfile, urllib.request, zipfile
from lxml import etree

ROOT = pathlib.Path(__file__).resolve().parents[2]
LIB = ROOT / "animations/library.json"
WORK = pathlib.Path(sys.argv[2]) if len(sys.argv) > 2 else pathlib.Path(tempfile.gettempdir()) / "lo-presets"
LO_COMMIT = "5c3c8f767b3732033b51a3f6bf620b36e2c42cb3"
EFFECTS_URL = f"https://raw.githubusercontent.com/LibreOffice/core/{LO_COMMIT}/sd/xml/effects.xml"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
q = lambda t: f"{{{P}}}{t}"

# ---------------------------------------------------------------- build
OOO = {"urn:oasis:names:tc:openoffice:xmlns:animation:1.0": "urn:oasis:names:tc:opendocument:xmlns:animation:1.0",
       "http://www.w3.org/2001/SMIL20": "urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0",
       "urn:oasis:names:tc:openoffice:xmlns:presentation:1.0": "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0",
       "http://www.w3.org/2000/svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
       "urn:oasis:names:tc:openoffice:xmlns:drawing:1.0": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"}
ANIM, SMIL, PRES = (OOO[k] for k in ("urn:oasis:names:tc:openoffice:xmlns:animation:1.0", "http://www.w3.org/2001/SMIL20",
                                     "urn:oasis:names:tc:openoffice:xmlns:presentation:1.0"))
DRAW, XMLNS = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0", "http://www.w3.org/XML/1998/namespace"
OLD_PRES = "urn:oasis:names:tc:openoffice:xmlns:presentation:1.0"


def _remap(el):
    for e in el.iter():
        if not isinstance(e.tag, str): continue
        qn = etree.QName(e)
        if qn.namespace in OOO: e.tag = f"{{{OOO[qn.namespace]}}}{qn.localname}"
        for k in list(e.attrib):
            qa = etree.QName(k)
            if qa.namespace in OOO:
                v = e.attrib.pop(k); e.set(f"{{{OOO[qa.namespace]}}}{qa.localname}", v)
    return el


def build():
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    WORK.mkdir(parents=True, exist_ok=True)
    eff = WORK / "effects.xml"
    if not eff.exists():
        eff.write_bytes(urllib.request.urlopen(EFFECTS_URL).read())
    items = []
    for grp in etree.parse(str(eff)).getroot():
        if not isinstance(grp.tag, str): continue
        node = next((e for e in grp.iter() if isinstance(e.tag, str) and e.get(f"{{{OLD_PRES}}}preset-id")), None)
        if node is None: continue
        pid = node.get(f"{{{OLD_PRES}}}preset-id")
        if not pid.startswith("ooo-") or pid.startswith("ooo-media"): continue
        items.append((pid, node.get(f"{{{OLD_PRES}}}preset-sub-type") or "", _remap(copy.deepcopy(grp))))
    prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    for i, (pid, sub, _) in enumerate(items):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.8)).text_frame.text = f"{i:03d} {pid} {sub}"
        sh = s.shapes.add_shape(1, Inches(4.5), Inches(2.6), Inches(4.3), Inches(2.2))
        sh.text_frame.text = "Выручка +23 %"
        sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor(0x1F, 0x4F, 0xFF)
        for r in sh.text_frame.paragraphs[0].runs: r.font.size = Pt(28); r.font.color.rgb = RGBColor(255, 255, 255)
    prs.save(WORK / "base.pptx")
    subprocess.run(["soffice", "--headless", "--convert-to", "odp", "--outdir", str(WORK), str(WORK / "base.pptx")], check=True, capture_output=True)
    z = zipfile.ZipFile(WORK / "base.odp")
    content = etree.fromstring(z.read("content.xml"))
    pages = content.findall(f".//{{{DRAW}}}page")
    assert len(pages) == len(items), (len(pages), len(items))
    leaves = ("set", "animate", "animateMotion", "animateColor", "animateTransform", "transitionFilter", "iterate", "audio", "command")
    for n, (page, (pid, sub, grp)) in enumerate(zip(pages, items)):
        sh = [c for c in page if etree.QName(c).localname == "custom-shape"][-1]
        sid = f"fx{n}"; sh.set(f"{{{XMLNS}}}id", sid); sh.set(f"{{{DRAW}}}id", sid)
        tr = etree.Element(f"{{{ANIM}}}par"); tr.set(f"{{{PRES}}}node-type", "timing-root")
        seq = etree.SubElement(tr, f"{{{ANIM}}}seq"); seq.set(f"{{{PRES}}}node-type", "main-sequence")
        g = copy.deepcopy(grp); seq.append(g)
        for e in g.iter():
            if isinstance(e.tag, str) and etree.QName(e).localname in leaves and \
                    not any(etree.QName(a).localname == "iterate" for a in e.iterancestors()):
                e.set(f"{{{SMIL}}}targetElement", sid)
        notes = page.find(f"{{{PRES}}}notes")
        notes.addprevious(tr) if notes is not None else page.append(tr)
    data = etree.tostring(content, xml_declaration=True, encoding="UTF-8")
    with zipfile.ZipFile(WORK / "all.odp", "w") as w:
        for info in z.infolist():
            w.writestr(info, data if info.filename == "content.xml" else z.read(info.filename),
                       compress_type=zipfile.ZIP_STORED if info.filename == "mimetype" else zipfile.ZIP_DEFLATED)
    subprocess.run(["soffice", "--headless", "--convert-to", "pptx", "--outdir", str(WORK), str(WORK / "all.odp")], check=True, capture_output=True)
    zp = zipfile.ZipFile(WORK / "all.pptx")
    names = sorted((n for n in zp.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)), key=lambda n: int(re.findall(r"\d+", n)[0]))
    out = []
    for name, (pid, sub, _) in zip(names, items):
        x = etree.fromstring(zp.read(name))
        pars = [c.getparent() for c in x.iter(q("cTn")) if c.get("presetClass")]
        if not pars: continue
        s = etree.tostring(pars[0], encoding="unicode")
        for v in {t.get("spid") for t in pars[0].iter(q("spTgt"))}: s = s.replace(f'spid="{v}"', 'spid="SPID"')
        s = re.sub(r'\s+xmlns(:\w+)?="[^"]+"', "", s)
        s = re.sub(r' (id|grpId)="\d+"', "", s)
        out.append({"pid": pid, "sub": sub, "xml": s})
    (WORK / "extracted.json").write_text(json.dumps(out, ensure_ascii=False, indent=1), "utf8")
    print(f"пресетов {len(items)}, извлечено {len(out)} → {WORK / 'extracted.json'}")


# ---------------------------------------------------------------- normalize
NS = f'xmlns:p="{P}" xmlns:a="{A}"'
TEXT_STYLE = {"style.color", "style.fontWeight", "style.fontStyle", "style.textDecorationUnderline", "style.fontSize", "style.fontFamily"}
LO_VARS = {"width": "#ppt_w", "height": "#ppt_h", "x": "#ppt_x", "y": "#ppt_y"}


def parse(xml):
    return etree.fromstring(f"<r {NS}>{xml}</r>")[0]


def dump(el):
    s = etree.tostring(el, encoding="unicode")
    return re.sub(r'\s+xmlns(:\w+)?="[^"]+"', "", s)


def _lo_color(v):
    """LibreOffice пишет цвет в <p:set> строкой rgb(B,G,R) со знаковыми байтами: rgb(-103,51,51) = #333399."""
    b, g, r = (int(t) & 255 for t in re.findall(r"-?\d+", v))
    return f"{r:02X}{g:02X}{b:02X}"


def _num(v):
    try:
        f = float(v)
    except ValueError:
        return None
    return f"{round(f, 4):g}"


def scale(top, ms):
    """Растягивает все вложенные длительности и задержки так, чтобы эффект шёл ms мс (как Timeline._scale)."""
    kids = [c for c in top.iter(q("cTn")) if c is not top]
    timed = [c for c in kids if (c.get("dur") or "").isdigit() and int(c.get("dur")) > 1]
    end = max([int(c.get("dur")) + sum(int(x.get("delay") or 0) for x in c.iterfind(f"{q('stCondLst')}/{q('cond')}")) for c in timed] or [0])
    if not end: return
    k = ms / end
    for c in kids:
        if c in timed: c.set("dur", str(max(1, round(int(c.get("dur")) * k))))
        for x in c.iterfind(f"{q('stCondLst')}/{q('cond')}"):
            if (x.get("delay") or "0").isdigit(): x.set("delay", str(round(int(x.get("delay") or 0) * k)))
    it = top.find(q("iterate"))
    if it is not None and it.find(q("tmAbs")) is not None:
        t = it.find(q("tmAbs")); t.set("val", str(max(1, round(int(t.get("val")) * k))))


def normalize(xml, cls=None, pid=None, sub=None, dur=None, drop_iterate=False, text_only=False):
    """XML из LibreOffice → вид, в котором его сохраняет PowerPoint.
    text_only: эффект только для текста; заливку фигуры не трогаем, иначе текст сольётся с фоном."""
    par = parse(xml)
    top = par.find(q("cTn"))
    if text_only:
        kids = top.find(q("childTnLst"))
        for b in list(kids):
            if {a.text for a in b.iter(q("attrName"))} & {"fillcolor", "fill.type", "fill.on"}: kids.remove(b)
    cls, pid = cls or top.get("presetClass"), pid if pid is not None else int(top.get("presetID"))
    sub = sub if sub is not None else int(top.get("presetSubtype") or 0)
    # порядок атрибутов как у PowerPoint: presetID presetClass presetSubtype [accel decel] fill nodeType
    rest = {k: v for k, v in top.attrib.items() if k not in ("presetID", "presetClass", "presetSubtype", "fill", "nodeType")}
    if cls == "path": rest = {"accel": "50000", "decel": "50000", **rest}
    fill = top.get("fill") or "hold"
    for k in list(top.attrib): del top.attrib[k]
    top.set("presetID", str(pid)); top.set("presetClass", cls); top.set("presetSubtype", str(sub))
    for k, v in rest.items(): top.set(k, v)
    top.set("fill", fill); top.set("nodeType", "NODETYPE")
    if drop_iterate and top.find(q("iterate")) is not None: top.remove(top.find(q("iterate")))
    for b in par.iter(q("cBhvr")):
        if b.get("additive") == "repl": del b.attrib["additive"]
        names = {a.text for a in b.iter(q("attrName"))}
        if names & TEXT_STYLE and b.get("override") is None: b.set("override", "childStyle")
    for tav in par.iter(q("tav")):
        f = tav.get("fmla")
        if f:
            for lo, pp in LO_VARS.items(): f = re.sub(rf"(?<![#\w]){lo}(?!\w)", pp, f)
            tav.set("fmla", f)
    for sv in list(par.iter(q("strVal"))):
        v = sv.get("val").replace("ma#ppt_x(", "max(")                # LibreOffice заменил x и внутри max(
        sv.set("val", re.sub(r"\d+\.\d{6,}", lambda m: _num(m.group()), v))
        v = sv.get("val")
        if v.startswith("rgb("):                                        # цвет строкой → <p:clrVal>
            clr = etree.SubElement(sv.getparent(), q("clrVal")); etree.SubElement(clr, f"{{{A}}}srgbClr").set("val", _lo_color(v))
            sv.addprevious(clr); sv.getparent().remove(sv)
        elif sv.getparent().tag == q("val") and _num(v) is not None and re.fullmatch(r"-?\d+(\.\d+)?", v):
            fv = etree.Element(q("fltVal")); fv.set("val", _num(v)); sv.addprevious(fv); sv.getparent().remove(sv)
    for m in par.iter(q("animMotion")):
        m.set("pathEditMode", m.get("pathEditMode") or "relative")
        b = m.find(q("cBhvr"))
        if b.find(q("attrNameLst")) is None:
            lst = etree.SubElement(b, q("attrNameLst"))
            for a in ("ppt_x", "ppt_y"): etree.SubElement(lst, q("attrName")).text = a
    if cls == "emph" and pid == 2:                                      # «Сменить шрифт»: шрифт из базы
        for sv in par.iter(q("strVal")):
            if sv.get("val") == "Times New Roman": sv.set("val", "Source Serif 4")
    if dur: scale(top, dur)
    return dump(par)


def total_ms(xml):
    top = parse(xml).find(q("cTn")); end = 0
    for c in top.iter(q("cTn")):
        d = c.get("dur") or ""
        if c is not top and d.isdigit():
            st = sum(int(x.get("delay") or 0) for x in c.iterfind(f"{q('stCondLst')}/{q('cond')}") if (x.get("delay") or "0").isdigit())
            end = max(end, st + int(d) * (2 if c.get("autoRev") == "1" else 1))
    return end


# ---------------------------------------------------------------- что добавляем
IN, OUT, EMPH, PATH = "Появление", "Исчезновение", "Выделение", "Путь перемещения"
SIDES = {"from-bottom": 4, "from-left": 8, "from-right": 2, "from-top": 1, "from-bottom-left": 12, "from-bottom-right": 6,
         "from-top-left": 9, "from-top-right": 3}
TO = {"to-bottom": 4, "to-left": 8, "to-right": 2, "to-top": 1, "to-bottom-left": 12, "to-bottom-right": 6, "to-top-left": 9, "to-top-right": 3}
STRIPS = {12: "right-down", 9: "right-up", 6: "left-down", 3: "left-up"}
RU = {"from-bottom": "снизу", "from-left": "слева", "from-right": "справа", "from-top": "сверху", "from-bottom-left": "снизу слева",
      "from-bottom-right": "снизу справа", "from-top-left": "сверху слева", "from-top-right": "сверху справа",
      "to-bottom": "вниз", "to-left": "влево", "to-right": "вправо", "to-top": "вверх", "to-bottom-left": "вниз влево",
      "to-bottom-right": "вниз вправо", "to-top-left": "вверх влево", "to-top-right": "вверх вправо",
      "in": "к центру", "out": "от центра", "horizontal": "горизонтально", "vertical": "вертикально", "across": "поперёк", "down": "сверху вниз",
      "horizontal-in": "горизонтально к центру", "horizontal-out": "горизонтально от центра", "vertical-in": "вертикально к центру",
      "vertical-out": "вертикально от центра", "right-down": "вправо вниз", "right-up": "вправо вверх", "left-down": "влево вниз",
      "left-up": "влево вверх", "spokes-1": "1 спица", "spokes-2": "2 спицы", "spokes-3": "3 спицы", "spokes-4": "4 спицы",
      "spokes-8": "8 спиц", "in-from-screen-center": "из центра слайда", "in-slightly": "чуть меньше", "out-slightly": "чуть больше",
      "out-from-screen-bottom": "снизу слайда, крупно", "out-to-screen-center": "в центр слайда", "in-to-screen-bottom": "вниз слайда, крупно",
      "up": "вверх", "down-float": "вниз"}

# LibreOffice даёт подтипы направлений «to-…» у выходов без номера: ставим номера PowerPoint.
# Имена вариантов: как в «Параметрах эффектов» PowerPoint, латиницей.
def v_dirs(names, table=None):
    return {n: (n, (table or SIDES)[n]) for n in names}


V_INOUT = {"in": ("in", 16), "out": ("out", 32)}
V_BARS = {"vertical": ("horizontal", 10), "horizontal": ("vertical", 5)}       # LibreOffice называет по движению, PowerPoint по полосам
V_CHECK = {"across": ("across", 10), "downward": ("down", 5)}
V_SPLIT = {s: (s, n) for s, n in (("horizontal-in", 26), ("horizontal-out", 42), ("vertical-in", 21), ("vertical-out", 37))}
V_STRIPS = {lo: (STRIPS[n], n) for lo, n in (("left-to-bottom", 12), ("left-to-top", 9), ("right-to-bottom", 6), ("right-to-top", 3))}
V_WHEEL = {str(n): (f"spokes-{n}", n) for n in (1, 2, 3, 4, 8)}
V_ZOOM_IN = {"in": ("in", 16), "out": ("out", 32), "in-from-screen-center": ("in-from-screen-center", 528), "in-slightly": ("in-slightly", 272),
             "out-slightly": ("out-slightly", 288), "out-from-screen-center": ("out-from-screen-bottom", 36)}
V_ZOOM_OUT = {"out": ("out", 32), "in": ("in", 16), "out-slightly": ("out-slightly", 288), "in-slightly": ("in-slightly", 272),
              "544": ("out-to-screen-center", 544), "20": ("in-to-screen-bottom", 20)}
V_STRETCH = {"across": ("across", 10), "from-bottom": ("from-bottom", 4), "from-left": ("from-left", 8), "from-right": ("from-right", 2), "from-top": ("from-top", 1)}

# новые эффекты: (пресет LibreOffice, ключ, группа, имя PowerPoint, по-русски, деловой балл, когда брать, длительность мс или None, варианты, без iterate)
NEW = [
    # --- появление
    ("entrance-fly-in-slow", "crawl_in", IN, "Crawl In", "Медленный въезд", 2, "Медленно въезжает из-за края: лента логотипов партнёров, бегущая строка", 3000, v_dirs(["from-bottom", "from-left", "from-right", "from-top"])),
    ("entrance-flash-once", "flash_once", IN, "Flash Once", "Вспышка", 1, "Мелькает на секунду и пропадает: короткая подсказка", None, None),
    ("entrance-spiral-in", "spiral_in", IN, "Spiral In", "Спираль", 1, "Влетает по спирали из угла слайда: только игровые показы", 1000, None),
    ("entrance-swivel", "basic_swivel", IN, "Basic Swivel", "Простое вращение", 1, "Карточка разворачивается вокруг своей оси, как перевёрнутая", 1000, {"vertical": ("vertical", 10), "horizontal": ("horizontal", 5)}),
    ("entrance-boomerang", "boomerang", IN, "Boomerang", "Бумеранг", 1, "Влетает справа по дуге и разворачивается: неформальные показы", None, None),
    ("entrance-colored-lettering", "color_typewriter", IN, "Color Typewriter", "Цветная машинка", 1, "Буквы появляются по одной, вспыхивая цветом: заставка, промо", None, None),
    ("entrance-movie-credits", "credits", IN, "Credits", "Титры", 2, "Текст проезжает снизу вверх через весь слайд: благодарности и команда в финале", 12000, None),
    ("entrance-ease-in", "ease_in", IN, "Ease In", "Плавный въезд", 3, "Подпись чуть въезжает слева и проявляется: вывод под графиком, строка итога", 750, None),
    ("entrance-float", "float", IN, "Float", "Парение", 1, "Влетает сверху справа с поворотом и мягко садится на место", None, None),
    ("entrance-breaks", "light_speed", IN, "Light Speed", "Скорость света", 1, "Влетает слева и резко тормозит с наклоном: анонс, промо", None, None),
    ("entrance-pinwheel", "pinwheel", IN, "Pinwheel", "Вертушка", 1, "Раскручивается из точки: только развлекательные показы", 1000, None),
    ("entrance-falling-in", "swish", IN, "Swish", "Падение с покачиванием", 1, "Буквы падают сверху и покачиваются: афиша", None, None),
    ("entrance-thread", "thread", IN, "Thread", "Нить", 1, "Вытягивается тонкой нитью и раскрывается по высоте", None, None),
    ("entrance-unfold", "unfold", IN, "Unfold", "Разворачивание", 2, "Заголовок проявляется по буквам с лёгким сдвигом", None, None),
    ("entrance-center-revolve", "center_revolve", IN, "Center Revolve", "Вращение вокруг центра", 1, "Поднимается снизу по дуге", None, None),
    ("entrance-descend", "float_down", IN, "Float Down", "Плавное снижение", 3, "Опускается сверху с проявлением: пара к float_in, подписи над графиком", None, None),
    ("entrance-sling", "sling", IN, "Sling", "Праща", 1, "Вылетает из-за края с разворотом", None, None),
    ("entrance-magnify", "magnify", IN, "Magnify", "Лупа", 1, "Вырастает из точки с переувеличением: только промо", None, None),
    ("entrance-curve-up", "curve_up", IN, "Curve Up", "Дуга вверх", 1, "Поднимается снизу по дуге, уменьшаясь до своего размера", None, None),
    ("entrance-glide", "glide", IN, "Glide", "Скольжение", 2, "Скользит слева и раскрывается из узкой полоски", None, None),
    ("entrance-flip", "flip", IN, "Flip", "Сальто", 1, "Буквы падают сверху с переворотом", None, None),
    ("entrance-fold", "fold", IN, "Fold", "Складывание", 1, "Раскрывается из широкой полоски снизу слайда", None, None),
    # --- исчезновение
    ("exit-crawl-out", "crawl_out", OUT, "Crawl Out", "Медленный выезд", 2, "Медленно уезжает за край: лента логотипов, бегущая строка", 3000, v_dirs(["to-bottom", "to-left", "to-right", "to-top"], TO)),
    ("exit-diamond", "diamond_out", OUT, "Diamond Out", "Ромб, выход", 1, "Схлопывается ромбом: пара к diamond_in", 500, V_INOUT),
    ("exit-flash-once", "flash_once_out", OUT, "Flash Once Out", "Вспышка, выход", 1, "Мигает и исчезает", None, None),
    ("exit-peek-out", "peek_out", OUT, "Peek Out", "Уход за край", 2, "Ныряет за собственный край: убрать карточку, не отвлекая от соседних", 500,
     {k: (k.replace("from", "to"), n) for k, n in (("from-bottom", 4), ("from-left", 8), ("from-right", 2), ("from-top", 1))}),
    ("exit-plus", "plus_out", OUT, "Plus Out", "Плюс, выход", 1, "Схлопывается крестом: пара к plus_in", 500, V_INOUT),
    ("exit-diagonal-squares", "strips_out", OUT, "Strips Out", "Диагональные полосы, выход", 1, "Уходит полосами по диагонали в угол", 500, V_STRIPS),
    ("exit-wedge", "wedge_out", OUT, "Wedge Out", "Сектор, выход", 2, "Кольцо или сектор закрывается по кругу", 500, None),
    ("exit-contract", "contract", OUT, "Contract", "Сжатие", 3, "Слегка сжимается и гаснет: пара к expand", 700, None),
    ("exit-fade-out-and-swivel", "swivel_out", OUT, "Swivel Out", "Вращение, выход", 2, "Разворачивается ребром и гаснет: пара к swivel", 1000, None, True),
    ("exit-center-revolve", "center_revolve_out", OUT, "Center Revolve Out", "Вращение вокруг центра, выход", 1, "Уходит вниз по дуге", None, None),
    ("exit-collapse", "collapse", OUT, "Collapse", "Схлопывание", 2, "Сжимается к вертикальной оси: пара к stretch", None, {"across": ("across", 10)}),
    ("exit-colored-lettering", "color_typewriter_out", OUT, "Color Typewriter Out", "Цветная машинка, выход", 1, "Буквы гаснут по одной со вспышкой цвета", None, None),
    ("exit-ease-out", "ease_out", OUT, "Ease Out", "Плавный выезд", 3, "Чуть сдвигается влево и гаснет: пара к ease_in", 750, None),
    ("exit-turn-and-grow", "shrink_turn", OUT, "Shrink & Turn", "Уменьшение с поворотом", 1, "Уменьшается с поворотом: пара к grow_turn", None, None, True),
    ("exit-sink-down", "sink_down", OUT, "Sink Down", "Погружение", 2, "Проваливается вниз за край слайда: пара к rise_up", None, None),
    ("exit-spin-out", "spinner_out", OUT, "Spinner Out", "Вращение с уменьшением", 1, "Уменьшается в точку с вращением: пара к spinner", None, None),
    ("exit-stretchy", "stretchy", OUT, "Stretchy", "Растяжение, выход", 2, "Растягивается вширь и гаснет: пара к compress", 700, None),
    ("exit-unfold", "unfold_out", OUT, "Unfold Out", "Разворачивание, выход", 1, "Буквы уходят влево и гаснут", None, None),
    ("exit-zoom", "basic_zoom_out", OUT, "Basic Zoom Out", "Масштаб, выход", 2, "Уменьшается в точку или уходит в центр слайда: пара к basic_zoom", None, V_ZOOM_OUT),
    ("exit-boomerang", "boomerang_out", OUT, "Boomerang Out", "Бумеранг, выход", 1, "Улетает по дуге с разворотом", None, None),
    ("exit-bounce", "bounce_out", OUT, "Bounce Out", "Выскакивание, выход", 1, "Ускакивает вправо и проваливается", None, None),
    ("exit-movie-credits", "credits_out", OUT, "Credits Out", "Титры, выход", 1, "Уезжает вверх за край слайда", 12000, None),
    ("exit-curve-down", "curve_down", OUT, "Curve Down", "Дуга вниз", 1, "Уходит вниз по дуге, увеличиваясь", None, None),
    ("exit-flip", "flip_out", OUT, "Flip Out", "Сальто, выход", 1, "Буквы улетают вниз с переворотом", None, None),
    ("exit-float", "float_away", OUT, "Float Out (Float)", "Парение, выход", 1, "Улетает вверх и вправо с поворотом", None, None),
    ("exit-fold", "fold_out", OUT, "Fold Out", "Складывание, выход", 1, "Складывается в полоску и уходит вниз", None, None),
    ("exit-glide", "glide_out", OUT, "Glide Out", "Скольжение, выход", 2, "Уезжает вправо, сжимаясь в полоску", None, None),
    ("exit-breaks", "light_speed_out", OUT, "Light Speed Out", "Скорость света, выход", 1, "Срывается с места с наклоном и улетает", None, None),
    ("exit-magnify", "magnify_out", OUT, "Magnify Out", "Лупа, выход", 1, "Раздувается и исчезает", None, None),
    ("exit-pinwheel", "pinwheel_out", OUT, "Pinwheel Out", "Вертушка, выход", 1, "Скручивается в точку", 1000, None),
    ("exit-sling", "sling_out", OUT, "Sling Out", "Праща, выход", 1, "Отлетает за край с разворотом", None, None),
    ("exit-spiral-out", "spiral_out", OUT, "Spiral Out", "Спираль, выход", 1, "Улетает по спирали в угол", None, None),
    ("exit-swish", "swish_out", OUT, "Swish Out", "Взмах, выход", 1, "Буквы улетают вверх с покачиванием", None, None),
    ("exit-swivel", "basic_swivel_out", OUT, "Basic Swivel Out", "Простое вращение, выход", 1, "Разворачивается ребром и исчезает", 1000, {"vertical": ("vertical", 10)}),
    ("exit-thread", "thread_out", OUT, "Thread Out", "Нить, выход", 1, "Сжимается в нить и уходит", None, None),
    ("exit-whip", "whip_out", OUT, "Whip Out", "Кнут, выход", 1, "Буквы хлёстко сжимаются и исчезают", None, None),
    # --- выделение
    ("emphasis-font", "change_font", EMPH, "Change Font", "Смена шрифта", 1, "Слово меняет шрифт: «до и после» в бренд-разделе", None, None),
    ("emphasis-font-size", "font_size", EMPH, "Change Font Size", "Размер шрифта", 2, "Цифра вырастает в 1,5 раза и остаётся крупной: акцент на итоге", 500, None),
    ("emphasis-font-style", "font_style", EMPH, "Change Font Style", "Начертание", 1, "Текст становится курсивом, полужирным и подчёркнутым", None, None),
    ("emphasis-bold-flash", "bold_flash", EMPH, "Bold Flash", "Вспышка полужирным", 2, "Слово на миг становится полужирным: «вот здесь»", 1000, None),
    ("emphasis-color-over-by-word", "brush_color", EMPH, "Brush Color", "Цвет кистью", 2, "Текст перекрашивается по буквам, как кистью: color=\"HEX\"", None, None),
    ("emphasis-color-blend", "object_color", EMPH, "Object Color", "Цвет объекта", 3, "Плашка и её текст плавно перекрашиваются: «этот вариант выбираем»; color=\"HEX\"", None, None),
    ("emphasis-color-over-by-letter", "color_wave", EMPH, "Color Wave", "Цветная волна", 1, "Цвет пробегает волной по буквам и возвращается", None, None),
    ("emphasis-complementary-color", "complementary_color", EMPH, "Complementary Color", "Дополнительный цвет", 2, "Цвет сдвигается по кругу на 120°: «было и стало» одним объектом", None, None),
    ("emphasis-complementary-color-2", "complementary_color_2", EMPH, "Complementary Color 2", "Дополнительный цвет 2", 1, "Цвет сдвигается по кругу на 180°", None, None),
    ("emphasis-contrasting-color", "contrasting_color", EMPH, "Contrasting Color", "Контрастный цвет", 1, "Резкая смена цвета на контрастный", None, None),
    ("emphasis-darken", "darken", EMPH, "Darken", "Затемнение", 3, "Объект темнеет: вариант отпал, этап пройден", None, None),
    ("emphasis-lighten", "lighten", EMPH, "Lighten", "Осветление", 3, "Объект светлеет: вывести второстепенное из фокуса, не убирая его", None, None),
    ("emphasis-vertical-highlight", "vertical_highlight", EMPH, "Vertical Highlight", "Вертикальная подсветка", 1, "Вытягивается вверх с перекраской и возвращается", None, None),
    ("emphasis-grow-with-color", "grow_with_color", EMPH, "Grow With Color", "Рост с цветом", 2, "Буквы увеличиваются и перекрашиваются", None, None),
    ("emphasis-shimmer", "shimmer", EMPH, "Shimmer", "Мерцание", 1, "Буквы подрагивают: только развлекательные показы", None, None),
    ("emphasis-blast", "blast", EMPH, "Blast", "Взрыв", 1, "Сплющивается и раздувается с перекраской", None, None),
    ("emphasis-style-emphasis", "style_emphasis", EMPH, "Style Emphasis", "Выделение стилем", 2, "Текст становится полужирным курсивом, подчёркнутым и цветным", None, None),
]

# эффекты только для текста: перекрашивают буквы, а не фигуру
TEXT_ONLY = {"brush_color", "color_wave", "grow_with_color", "color_typewriter", "color_typewriter_out"}

# пути: (пресет, ключ, имя PowerPoint, по-русски, балл, когда брать)
PATHS = [
    ("4-point-star", "path_star4", "4 Point Star", "Звезда, 4 луча", 1, "Декоративный путь: праздник, игра"),
    ("5-point-star", "path_star5", "5 Point Star", "Звезда, 5 лучей", 1, "Декоративный путь: награда, рейтинг"),
    ("6-point-star", "path_star6", "6 Point Star", "Звезда, 6 лучей", 1, "Декоративный путь"),
    ("8-point-star", "path_star8", "8 Point Star", "Звезда, 8 лучей", 1, "Декоративный путь"),
    ("crescent-moon", "path_moon", "Crescent Moon", "Полумесяц", 1, "Декоративный путь"),
    ("diamond", "path_diamond", "Diamond", "Ромб", 1, "Объект обходит ромб и возвращается"),
    ("equal-triangle", "path_triangle", "Equal Triangle", "Треугольник", 2, "Обход трёх вершин: цикл из трёх шагов"),
    ("oval", "path_football", "Football", "Овал", 2, "Мягкий круг по овалу: цикл, повторяемый процесс"),
    ("heart", "path_heart", "Heart", "Сердце", 1, "Декоративный путь: HR, благодарность"),
    ("hexagon", "path_hexagon", "Hexagon", "Шестиугольник", 1, "Обход шести вершин"),
    ("octagon", "path_octagon", "Octagon", "Восьмиугольник", 1, "Обход восьми вершин"),
    ("parallelogram", "path_parallelogram", "Parallelogram", "Параллелограмм", 1, "Обход по параллелограмму"),
    ("pentagon", "path_pentagon", "Pentagon", "Пятиугольник", 1, "Обход пяти вершин"),
    ("right-triangle", "path_right_triangle", "Right Triangle", "Прямоугольный треугольник", 1, "Обход по прямоугольному треугольнику"),
    ("square", "path_square", "Square", "Квадрат", 2, "Объект обходит блок по периметру и возвращается"),
    ("teardrop", "path_teardrop", "Teardrop", "Капля", 1, "Декоративный путь"),
    ("trapezoid", "path_trapezoid", "Trapezoid", "Трапеция", 1, "Обход по трапеции"),
    ("arc-left", "path_arc_left", "Arc Left", "Дуга влево", 2, "Переброс объекта по дуге влево"),
    ("arc-right", "path_arc_right", "Arc Right", "Дуга вправо", 2, "Переброс объекта по дуге вправо"),
    ("arc-up", "path_arc_up", "Arc Up", "Дуга вверх", 2, "Переброс объекта по дуге вверх"),
    ("bounce-left", "path_bounce_left", "Bounce Left", "Прыжки влево", 1, "Шарик скачет влево по шагам шкалы"),
    ("curvy-left", "path_curvy_left", "Curvy Left", "Изгиб влево", 1, "Плавный изгиб влево"),
    ("curvy-right", "path_curvy_right", "Curvy Right", "Изгиб вправо", 1, "Плавный изгиб вправо"),
    ("decaying-wave", "path_decaying_wave", "Decaying Wave", "Затухающая волна", 1, "Колебания затихают: «волатильность снизилась»"),
    ("diagonal-up-right", "path_diagonal_up", "Diagonal Up Right", "Диагональ вверх вправо", 2, "Рост: объект поднимается по диагонали"),
    ("funnel", "path_funnel", "Funnel", "Воронка", 2, "Объект закручивается в воронку: «сужаем список»"),
    ("heartbeat", "path_heartbeat", "Heartbeat", "Кардиограмма", 1, "Пульс: медицина, мониторинг"),
    ("s-curve-1", "path_s_curve", "S Curve 1", "S-кривая", 2, "Плавный переход между уровнями"),
    ("s-curve-2", "path_s_curve_2", "S Curve 2", "S-кривая 2", 1, "S-кривая в другую сторону"),
    ("spiral-left", "path_spiral_left", "Spiral Left", "Спираль влево", 1, "Декоративный путь"),
    ("spiral-right", "path_spiral_right", "Spiral Right", "Спираль вправо", 1, "Декоративный путь"),
    ("spring", "path_spring", "Spring", "Пружина", 1, "Декоративный путь"),
    ("stairs-down", "path_stairs_down", "Stairs Down", "Ступени вниз", 2, "Снижение по шагам: затраты, сроки по этапам"),
    ("turn-down", "path_turn_down", "Turn Down", "Поворот вниз", 2, "Вправо и вниз: перенос в следующую колонку"),
    ("turn-down-right", "path_turn_down_right", "Turn Down Right", "Поворот вниз вправо", 2, "Вниз и вправо: из списка в выбранное"),
    ("turn-up", "path_turn_up", "Turn Up", "Поворот вверх", 2, "Вправо и вверх: перенос на уровень выше"),
    ("turn-up-right", "path_turn_up_right", "Turn Up Right", "Поворот вверх вправо", 2, "Вверх и вправо: повышение, рост"),
    ("wave", "path_wave_line", "Wave", "Волна вправо", 1, "Плавная волна: звук, сигнал"),
    ("bean", "path_bean", "Bean", "Фасоль", 1, "Декоративный путь"),
    ("buzz-saw", "path_buzz_saw", "Buzz Saw", "Пила", 1, "Декоративный путь"),
    ("curved-square", "path_curved_square", "Curved Square", "Скруглённый квадрат", 1, "Мягкий обход по периметру"),
    ("curved-x", "path_curved_x", "Curved X", "Изогнутый крест", 1, "Декоративный путь"),
    ("curvy-star", "path_curvy_star", "Curvy Star", "Изогнутая звезда", 1, "Декоративный путь"),
    ("figure-8-four", "path_figure8_four", "Figure 8 Four", "Четыре восьмёрки", 1, "Декоративный путь"),
    ("horizontal-figure-8", "path_figure8_h", "Horizontal Figure 8", "Горизонтальная восьмёрка", 1, "Бесконечность: цикл, непрерывный процесс"),
    ("inverted-square", "path_inverted_square", "Inverted Square", "Вогнутый квадрат", 1, "Декоративный путь"),
    ("inverted-triangle", "path_inverted_triangle", "Inverted Triangle", "Вогнутый треугольник", 1, "Декоративный путь"),
    ("neutron", "path_neutron", "Neutron", "Нейтрон", 1, "Орбиты атома: наука, технологии"),
    ("peanut", "path_peanut", "Peanut", "Арахис", 1, "Декоративный путь"),
    ("clover", "path_clover", "Clover", "Клевер", 1, "Декоративный путь"),
    ("pointy-star", "path_pointy_star", "Pointy Star", "Острая звезда", 1, "Декоративный путь"),
    ("swoosh", "path_swoosh", "Swoosh", "Росчерк", 1, "Росчерк: подпись, финал"),
    ("vertical-figure-8", "path_figure8_v", "Vertical Figure 8", "Вертикальная восьмёрка", 1, "Декоративный путь"),
]
# пути второй волны были самодельными (presetID 0): ставим на их место настоящие пресеты PowerPoint
PATH_UPGRADE = {"path_down": ("down", "Down"), "path_left": ("left", "Left"), "path_diagonal": ("diagonal-down-right", "Diagonal Down Right"),
                "path_zigzag": ("zigzag", "Zigzag"), "path_wave": ("sine-wave", "Sine Wave"), "path_bounce": ("bounce-right", "Bounce Right"),
                "path_loop": ("loop-de-loop", "Loop de Loop")}

# направления к эффектам, что уже есть. mode: swap — свой XML, меняем фильтр и подтип; fly — свой XML, меняем стартовые координаты;
# lo — XML LibreOffice; peek — по образцу PowerPoint (сдвиг на 1,125 размера + шторка)
EXTEND = {
    "fly_in": ("entrance-fly-in", v_dirs(list(SIDES)), "fly"),
    "fly_out": ("exit-fly-out", v_dirs(list(TO), TO), "fly"),
    "wipe_in": ("entrance-wipe", v_dirs(["from-bottom", "from-left", "from-right", "from-top"]), "swap"),
    "wipe_out": ("exit-wipe", v_dirs(["from-bottom", "from-left", "from-right", "from-top"]), "swap"),
    "split_in": ("entrance-split", V_SPLIT, "swap"),
    "split_out": ("exit-split", V_SPLIT, "swap"),
    "wheel_in": ("entrance-wheel", V_WHEEL, "swap"),
    "wheel_out": ("exit-wheel", V_WHEEL, "swap"),
    "blinds_in": ("entrance-venetian-blinds", V_BARS, "swap"),
    "blinds_out": ("exit-venetian-blinds", V_BARS, "swap"),
    "random_bars_in": ("entrance-random-bars", V_BARS, "swap"),
    "random_bars_out": ("exit-random-bars", V_BARS, "swap"),
    "checkerboard_in": ("entrance-checkerboard", V_CHECK, "swap"),
    "checkerboard_out": ("exit-checkerboard", V_CHECK, "swap"),
    "box_in": ("entrance-box", V_INOUT, "swap"),
    "shape_out": ("exit-box", V_INOUT, "swap"),
    "shape_in": ("entrance-circle", V_INOUT, "swap"),
    "circle_in": ("entrance-circle", V_INOUT, "swap"),
    "circle_out": ("exit-circle", V_INOUT, "swap"),
    "diamond_in": ("entrance-diamond", V_INOUT, "swap"),
    "plus_in": ("entrance-plus", V_INOUT, "swap"),
    "strips_in": ("entrance-diagonal-squares", V_STRIPS, "swap"),
    "basic_zoom": ("entrance-zoom", V_ZOOM_IN, "lo"),
    "stretch": ("entrance-stretchy", V_STRETCH, "lo"),
    "peek_in": ("entrance-peek-in", v_dirs(["from-bottom", "from-left", "from-right", "from-top"]), "peek"),
}
PEEK = {"from-bottom": ("ppt_y", "#ppt_y+#ppt_h*1.125000", "wipe(up)"), "from-top": ("ppt_y", "#ppt_y-#ppt_h*1.125000", "wipe(down)"),
        "from-left": ("ppt_x", "#ppt_x-#ppt_w*1.125000", "wipe(right)"), "from-right": ("ppt_x", "#ppt_x+#ppt_w*1.125000", "wipe(left)")}

# переходы: варианты (имя → XML). dir у PowerPoint — направление движения: l = влево (новый слайд входит справа)
D4 = {"left": "l", "right": "r", "up": "u", "down": "d"}
D8 = {**D4, "left-up": "lu", "right-up": "ru", "left-down": "ld", "right-down": "rd"}
TRANS = {
    "morph": {k: f'<p159:morph option="{v}"/>' for k, v in (("by-object", "byObject"), ("by-word", "byWord"), ("by-char", "byChar"))},
    "fade": {"smooth": "<p:fade/>", "through-black": '<p:fade thruBlk="1"/>'},
    "push": {k: f'<p:push dir="{v}"/>' for k, v in D4.items()},
    "wipe": {k: f'<p:wipe dir="{v}"/>' for k, v in D4.items()},
    "split": {f"{o}-{d}": f'<p:split orient="{o}" dir="{d}"/>' for o in ("horz", "vert") for d in ("in", "out")},
    "reveal": {"smooth-left": '<p14:reveal dir="l"/>', "smooth-right": '<p14:reveal dir="r"/>',
               "black-left": '<p14:reveal thruBlk="1" dir="l"/>', "black-right": '<p14:reveal thruBlk="1" dir="r"/>'},
    "cut": {"plain": "<p:cut/>", "through-black": '<p:cut thruBlk="1"/>'},
    "random_bars": {"vert": '<p:randomBar dir="vert"/>', "horz": '<p:randomBar dir="horz"/>'},
    "shape": {"circle": "<p:circle/>", "diamond": "<p:diamond/>", "plus": "<p:plus/>", "in": '<p:zoom dir="in"/>', "out": '<p:zoom dir="out"/>'},
    "uncover": {k: f'<p:pull dir="{v}"/>' for k, v in D8.items()},
    "cover": {k: f'<p:cover dir="{v}"/>' for k, v in D8.items()},
    "checkerboard": {"horz": '<p:checker dir="horz"/>', "vert": '<p:checker dir="vert"/>'},
    "blinds": {"horz": '<p:blinds dir="horz"/>', "vert": '<p:blinds dir="vert"/>'},
    "comb": {"horz": '<p:comb dir="horz"/>', "vert": '<p:comb dir="vert"/>'},
    "clock": {"clockwise": '<p:wheel spokes="1"/>', "counterclockwise": '<p14:wheelReverse spokes="1"/>', "wedge": "<p:wedge/>"},
    "ripple": {k: f'<p14:ripple dir="{v}"/>' for k, v in (("center", "center"), ("left-up", "lu"), ("right-up", "ru"), ("left-down", "ld"), ("right-down", "rd"))},
    "glitter": {f"{p}-{k}": f'<p14:glitter dir="{v}" pattern="{p}"/>' for p in ("diamond", "hexagon") for k, v in D4.items()},
    "vortex": {k: f'<p14:vortex dir="{v}"/>' for k, v in D4.items()},
    "shred": {"strips-in": '<p14:shred pattern="strip" dir="in"/>', "strips-out": '<p14:shred pattern="strip" dir="out"/>',
              "particles-in": '<p14:shred pattern="rectangle" dir="in"/>', "particles-out": '<p14:shred pattern="rectangle" dir="out"/>'},
    "switch": {"left": '<p14:switch dir="l"/>', "right": '<p14:switch dir="r"/>'},
    "flip": {"left": '<p14:flip dir="l"/>', "right": '<p14:flip dir="r"/>'},
    "gallery": {"left": '<p14:gallery dir="l"/>', "right": '<p14:gallery dir="r"/>'},
    "cube": {k: f'<p14:prism dir="{v}"/>' for k, v in D4.items()},
    "box": {k: f'<p14:prism dir="{v}" isInverted="1"/>' for k, v in D4.items()},
    "rotate": {k: f'<p14:prism dir="{v}" isContent="1"/>' for k, v in D4.items()},
    "orbit": {k: f'<p14:prism dir="{v}" isContent="1" isInverted="1"/>' for k, v in D4.items()},
    "doors": {"vert": '<p14:doors dir="vert"/>', "horz": '<p14:doors dir="horz"/>'},
    "window": {"vert": '<p14:window dir="vert"/>', "horz": '<p14:window dir="horz"/>'},
    "zoom": {"in": '<p14:warp dir="in"/>', "out": '<p14:warp dir="out"/>'},
    "ferris": {"left": '<p14:ferris dir="l"/>', "right": '<p14:ferris dir="r"/>'},
    "conveyor": {"left": '<p14:conveyor dir="l"/>', "right": '<p14:conveyor dir="r"/>'},
    "fly_through": {"in": '<p14:flythrough dir="in"/>', "out": '<p14:flythrough dir="out"/>',
                    "in-bounce": '<p14:flythrough dir="in" hasBounce="1"/>', "out-bounce": '<p14:flythrough dir="out" hasBounce="1"/>'},
    "pan": {k: f'<p14:pan dir="{v}"/>' for k, v in D4.items()},
    **{k: {"normal": f'<p15:prstTrans prst="{p}"/>', "mirrored": f'<p15:prstTrans prst="{p}" invX="1"/>'}
       for k, p in (("fall_over", "fallOver"), ("drape", "drape"), ("wind", "wind"), ("peel_off", "peelOff"), ("airplane", "airplane"), ("origami", "origami"))},
    "page_curl": {"double": '<p15:prstTrans prst="pageCurlDouble"/>', "double-mirrored": '<p15:prstTrans prst="pageCurlDouble" invX="1"/>',
                  "single": '<p15:prstTrans prst="pageCurlSingle"/>', "single-mirrored": '<p15:prstTrans prst="pageCurlSingle" invX="1"/>'},
}
NEW_TRANS = [
    dict(key="strips", group="Простые", name_en="Strips (legacy)", name_ru="Полосы по диагонали", business=1,
         use="Старый переход PowerPoint 2003: слайд проявляется полосами из угла", dur_ms=1000, xml='<p:strips dir="ru"/>',
         options="variants: left-up right-up left-down right-down", requires="p14",
         variants={k: f'<p:strips dir="{v}"/>' for k, v in (("left-up", "lu"), ("right-up", "ru"), ("left-down", "ld"), ("right-down", "rd"))}),
    dict(key="newsflash", group="Сложные", name_en="Newsflash (legacy)", name_ru="Газета", business=1,
         use="Старый переход: слайд влетает с вращением, как газетная полоса. Только шутка или ретро", dur_ms=1000, xml="<p:newsflash/>",
         requires="p14"),
]


R = lambda key, en, ru, biz, use, how: dict(key=key, kind="recipe", group="Готовый приём", name_en=en, name_ru=ru, business=biz, use=use, how=how)
NEW_RECIPES = [
    R("dim_previous", "Build with dim", "Пункт за пунктом с притушиванием", 3,
      "По клику новый тезис, предыдущий светлеет: в фокусе всегда один пункт, как на разборе у консультантов",
      "motion.dim_previous(slide, [p1, p2, p3])"),
    R("waterfall", "Waterfall bridge build", "Мост «было → стало»", 3,
      "Столбики водопада появляются слева направо: рост вытягивается снизу, снижение сверху",
      "motion.waterfall(slide, bars, negative=[2, 3])"),
    R("draw_line", "Draw line", "Линия прорисовывается", 3,
      "Подчёркивание, зачёркивание или стрелка прорисовываются по клику", "motion.draw_line(slide, line, \"from-left\")"),
    R("stack_build", "Stack build", "Слои снизу вверх", 3,
      "Слои архитектуры или пирамиды ложатся снизу вверх с шагом 0,15 с", "motion.stack_build(slide, [base, middle, top])"),
    R("before_after", "Before and after", "Было и стало", 3,
      "«Было» темнеет, «стало» въезжает справа: слайд «что изменилось»", "motion.before_after(slide, old_box, new_box)"),
    R("matrix_reveal", "Matrix reveal", "Матрица 2×2 по квадрантам", 3,
      "Сначала оси, затем квадранты по клику в порядке рассказа", "motion.matrix_reveal(slide, [x_axis, y_axis], [q1, q2, q3, q4])"),
]


# ---------------------------------------------------------------- сборка записей
def _lo(ex, pid, sub=None):
    return next(x for x in ex if x["pid"] == f"ooo-{pid}" and (sub is None or x["sub"] == sub))


def _filter_of(xml):
    m = re.search(r'filter="([^"]+)"', xml)
    return m.group(1) if m else None


def _variant_names(spec):
    return "variants: " + " ".join(f"{name} ({RU.get(name, name)})" for name, _ in spec.values())


def merge():
    ex = json.loads((WORK / "extracted.json").read_text("utf8"))
    lib = json.loads(LIB.read_text("utf8"))
    by = {e["key"]: e for e in lib}
    n = max(e["n"] for e in lib)
    added, extended = [], []

    def add(entry):
        nonlocal n
        if entry["key"] in by: return
        n += 1
        e = {"n": n, **entry}
        lib.append(e); by[e["key"]] = e; added.append(e["key"])

    # 1. новые эффекты
    for row in NEW:
        pid, key, group, en, ru, biz, use, dur, spec, *flags = row
        drop, txt = bool(flags and flags[0]), key in TEXT_ONLY
        if spec:
            variants = {}
            for lo_sub, (name, st) in spec.items():
                variants[name] = normalize(_lo(ex, pid, lo_sub)["xml"], sub=st, dur=dur, drop_iterate=drop, text_only=txt)
            first = next(iter(variants.values()))
        else:
            first = normalize(_lo(ex, pid)["xml"], dur=dur, drop_iterate=drop, text_only=txt); variants = None
        top = parse(first).find(q("cTn"))
        e = dict(key=key, kind="effect", group=group, name_en=en, name_ru=ru, business=biz, use=use, dur_ms=total_ms(first) or 1,
                 preset=[top.get("presetClass"), int(top.get("presetID")), int(top.get("presetSubtype"))], xml=first)
        if variants and len(variants) > 1:
            e["options"] = _variant_names(spec); e["variants"] = variants
        add(e)
    # 2. пути
    for pid, key, en, ru, biz, use in PATHS:
        x = normalize(_lo(ex, f"motionpath-{pid}")["xml"])
        top = parse(x).find(q("cTn"))
        add(dict(key=key, kind="effect", group=PATH, name_en=en, name_ru=ru, business=biz, use=use, dur_ms=total_ms(x),
                 preset=["path", int(top.get("presetID")), 0], xml=x))
    for key, (pid, en) in PATH_UPGRADE.items():
        e = by[key]
        if e["preset"][1] != 0: continue
        x = normalize(_lo(ex, f"motionpath-{pid}")["xml"])
        e.update(xml=x, name_en=en, dur_ms=total_ms(x), preset=["path", int(parse(x).find(q("cTn")).get("presetID")), 0])
        extended.append(key)
    # 3. направления к существующим эффектам
    for key, (pid, spec, mode) in EXTEND.items():
        e = by[key]
        if "variants" in e: continue
        own = e["xml"]; own_sub = e["preset"][2]
        variants = {}
        for lo_sub, (name, st) in spec.items():
            lo = _lo(ex, pid, lo_sub)["xml"]
            if mode == "swap":
                x = re.sub(r'presetSubtype="\d+"', f'presetSubtype="{st}"', own, count=1)
                x = x.replace(f'filter="{_filter_of(own)}"', f'filter="{_filter_of(lo)}"')
            elif mode == "fly":
                x = re.sub(r'presetSubtype="\d+"', f'presetSubtype="{st}"', own, count=1)
                mine, theirs = parse(x), parse(normalize(lo))
                for attr in ("ppt_x", "ppt_y"):
                    a = next(b for b in mine.iter(q("anim")) if b.find(f".//{q('attrName')}").text == attr)
                    b = next(b for b in theirs.iter(q("anim")) if b.find(f".//{q('attrName')}").text == attr)
                    for ta, tb in zip(a.iter(q("tav")), b.iter(q("tav"))):
                        va, vb = ta.find(f"{q('val')}/{q('strVal')}"), tb.find(f"{q('val')}/{q('strVal')}")
                        if va is not None and vb is not None:
                            want = vb.get("val") if e["preset"][0] == "entr" else vb.get("val").replace("#", "")
                            va.set("val", want)
                x = dump(mine)
            elif mode == "peek":
                attr, start, filt = PEEK[name]
                x = re.sub(r'presetSubtype="\d+"', f'presetSubtype="{st}"', own, count=1)
                x = x.replace("<p:attrName>ppt_y</p:attrName>", f"<p:attrName>{attr}</p:attrName>")
                x = x.replace('val="#ppt_y+#ppt_h*1.125000"', f'val="{start}"').replace('val="#ppt_y"/>', f'val="#{attr}"/>')
                x = x.replace('filter="wipe(up)"', f'filter="{filt}"')
            else:
                x = own if st == own_sub else normalize(lo, sub=st, dur=total_ms(own))
            variants[name] = x
        default = next((nm for nm, st in spec.values() if st == own_sub), next(iter(spec.values()))[0])
        if mode == "swap" and _filter_of(variants[default]) != _filter_of(own):   # прежний XML расходился с подтипом
            e["xml"] = variants[default]
        e["variants"] = variants
        e["options"] = _variant_names(spec) + f"; по умолчанию {default}"
        extended.append(key)
    # 4. float_out был самодельным с presetID 42 и движением вверх: ставим пресеты «Уплывание вверх / вниз»
    fo = by["float_out"]
    if "variants" not in fo:
        up, down = normalize(_lo(ex, "exit-ascend")["xml"]), normalize(_lo(ex, "exit-descend")["xml"])
        fo.update(xml=up, preset=["exit", 47, 0], name_en="Float Out", dur_ms=total_ms(up),
                  variants={"up": up, "down": down}, options="variants: up (вверх, presetID 47), down (вниз, presetID 42); по умолчанию up")
        extended.append("float_out")
    # 5. переходы
    for key, variants in TRANS.items():
        e = by[key]
        if "variants" in e: continue
        e["variants"] = variants
        e["options"] = (e.get("options") + "; " if e.get("options") else "") + "variants: " + " ".join(variants)
        extended.append(key)
    for t in NEW_TRANS:
        add(dict(kind="transition", **t))
    for r in NEW_RECIPES:
        add(r)
    order = {"transition": 0, "effect": 1, "recipe": 2}
    lib.sort(key=lambda e: (order[e["kind"]], e["n"]))
    LIB.write_text(json.dumps(lib, ensure_ascii=False, indent=1) + "\n", "utf8")
    print(f"добавлено {len(added)}, дополнено {len(extended)}, всего {len(lib)}")


if __name__ == "__main__":
    {"build": build, "merge": merge}[sys.argv[1]]()
