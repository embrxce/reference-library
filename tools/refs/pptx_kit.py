"""Общий набор для светлых деловых презентаций: тема файла, сетка, мотивы и 20 типовых макетов.

На нём собраны собственные референсы базы (tools/refs/make_light_decks.py). Агент может брать его
и для новой презентации:

    import sys; sys.path.insert(0, "pptx-reference-library/tools/refs")
    from pptx_kit import Deck, STYLES
    d = Deck(STYLES["clean-blue"], company="ООО «Ромашка»")
    d.cover("Цифровой склад за 90 дней", "Предложение для «Альфа-Логистик»", "Ташкент · 2026")
    d.numbers("Компания в цифрах", [("12 лет", "на рынке"), ("340", "проектов"), ("98 %", "продлевают договор")])
    d.save("out.pptx")

Каждый метод добавляет один слайд и возвращает его. Заголовок всегда в placeholder макета «Только заголовок»,
цвета и шрифты прописаны в теме файла, все фигуры, таблицы и графики родные: их можно править в PowerPoint.
"""
import copy, pathlib, re, sys
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[2] / "animations"))
import pptx_motion as motion

W, H = 13.333, 7.5
M = 0.6                       # поле слева и справа
TOP = 1.85                    # верх содержимого под заголовком
BOTTOM = 6.75                 # низ содержимого над подвалом


def rgb(h):
    return RGBColor.from_string(h.lstrip("#").upper())


def mix(a, b, t):
    """Смесь двух HEX-цветов: t=0 → a, t=1 → b."""
    a, b = a.lstrip("#"), b.lstrip("#")
    return "".join(f"{round(int(a[i:i+2], 16) * (1 - t) + int(b[i:i+2], 16) * t):02X}" for i in (0, 2, 4))


# Стиль: фон, карточки, текст, второстепенный текст, линии, акцент, шрифты, мотив, переход.
STYLES = {
    "clean-blue":   dict(bg="FFFFFF", card="F3F5F9", ink="111827", muted="6B7280", line="D9DEE7", accent="1F4FFF",
                         head="Inter SemiBold", body="Inter", motif="rule", transition="fade", radius=0.0),
    "warm-sand":    dict(bg="F7F2EA", card="FFFFFF", ink="2B2522", muted="7A6E66", line="E3D8CB", accent="C2562F",
                         head="Source Serif 4 SemiBold", body="Source Sans 3", motif="arc", transition="fade", radius=0.0),
    "emerald-soft": dict(bg="F3F6F4", card="FFFFFF", ink="10231B", muted="5E6E66", line="DCE5E0", accent="0E8A5F",
                         head="Onest SemiBold", body="Onest", motif="cards", transition="push", radius=0.12),
    "coral-product": dict(bg="FFFFFF", card="F6F4F2", ink="1D1D1F", muted="6E6E73", line="E5E2DF", accent="FF5A4E",
                          head="Montserrat ExtraBold", body="Inter", motif="diagonal", transition="push", radius=0.06),
    "lavender":     dict(bg="F6F4FF", card="FFFFFF", ink="1E1B3A", muted="6B6790", line="E2DDF7", accent="4B3FE0",
                         head="Mulish", body="Mulish", motif="circles", transition="fade", radius=0.18, head_bold=True),
    "mono-yellow":  dict(bg="FFFFFF", card="F4F4F1", ink="0B0B0B", muted="6A6A66", line="DDDDD8", accent="FFD60A",
                         head="Unbounded", body="Onest", motif="bar", transition="push", radius=0.0, accent_ink="0B0B0B", head_bold=True),
    "mint-tech":    dict(bg="FFFFFF", card="F2F7F6", ink="1B2524", muted="5F6B6A", line="D6E3E1", accent="00A88F",
                         head="IBM Plex Sans SemiBold", body="IBM Plex Sans", mono="IBM Plex Mono", motif="dots", transition="fade", radius=0.04),
    "ivory-gold":   dict(bg="FBF8F1", card="FFFFFF", ink="1E3B2F", muted="6F7A70", line="E4DCC8", accent="A8834B",
                         head="Cormorant Garamond SemiBold", body="Mulish", motif="frame", transition="fade", radius=0.0, head_scale=1.25),
    "sky-report":   dict(bg="FFFFFF", card="EEF6FF", ink="0F1E33", muted="5B6B80", line="D5E3F3", accent="1C8EF9",
                         head="Onest SemiBold", body="Onest", motif="gradient", transition="fade", radius=0.14),
    "orange-rail":  dict(bg="FFFFFF", card="F5F6F8", ink="1F2430", muted="667085", line="DDE1E7", accent="F26B1D",
                         head="Oswald", body="Onest", motif="rail", transition="push", radius=0.0, head_bold=True, head_scale=1.1),
    "swiss-red":    dict(bg="EFEFEC", card="FFFFFF", ink="111111", muted="5C5C5C", line="CFCFCB", accent="E30613",
                         head="Inter SemiBold", body="Inter", motif="swiss", transition="fade", radius=0.0),
    "teal-people":  dict(bg="FFFFFF", card="EFF8F8", ink="13282B", muted="5E7275", line="D3E6E6", accent="0F9D9A",
                         head="Onest SemiBold", body="Onest", motif="blob", transition="fade", radius=0.22),
    # Для руководителей и советов директоров: строгие, с местом под источник и выводом в заголовке (pptx_exec.ExecDeck).
    "consult-navy": dict(bg="FFFFFF", card="F2F4F8", ink="0B1F3A", muted="5A6478", line="D5DBE5", accent="1858C4",
                         head="Source Sans 3 SemiBold", body="Source Sans 3", motif="titlebar", transition="fade", radius=0.0),
    "advisory-green": dict(bg="FFFFFF", card="F1F6F3", ink="12241B", muted="5A6A61", line="D5E0D9", accent="0E7A4E",
                           head="IBM Plex Sans SemiBold", body="IBM Plex Sans", mono="IBM Plex Mono", motif="topline", transition="fade", radius=0.0),
    "board-graphite": dict(bg="F5F4F1", card="FFFFFF", ink="1E2125", muted="676B72", line="D9D7D1", accent="2E5B88",
                           head="Source Serif 4 SemiBold", body="Source Sans 3", motif="corner", transition="fade", radius=0.0),
    "law-classic":  dict(bg="FBFAF7", card="F3F0EA", ink="1A1A1A", muted="5F5B55", line="DCD6CC", accent="7A1F2B",
                         head="Lora", body="Source Sans 3", motif="doublerule", transition="fade", radius=0.0, head_bold=True),
    "bank-burgundy": dict(bg="FFFFFF", card="F6F3F4", ink="1C1A1F", muted="66606A", line="DDD6DA", accent="8A1538",
                          head="Source Serif 4 SemiBold", body="Inter", motif="band", transition="fade", radius=0.0),
    "ir-blue":      dict(bg="FFFFFF", card="F0F5F8", ink="0E1B2A", muted="56657A", line="D3DEE7", accent="00689E",
                         head="Inter SemiBold", body="Inter", mono="IBM Plex Mono", motif="ticker", transition="fade", radius=0.04),
    "keynote-dark": dict(bg="0C0E13", card="171A21", ink="F3F4F7", muted="9BA3B0", line="2A2F39", accent="FF7A3D",
                         head="Onest ExtraBold", body="Onest", motif="rule", transition="fade", radius=0.08, accent_ink="0C0E13",
                         good="3FD08A", warn="F2B53A", bad="FF5C5C"),
    "risk-slate":   dict(bg="F6F7F9", card="FFFFFF", ink="111827", muted="5B677A", line="D7DDE6", accent="C2410C",
                         head="IBM Plex Sans SemiBold", body="IBM Plex Sans", mono="IBM Plex Mono", motif="ticker", transition="fade", radius=0.04),
}
EXEC_STYLE_NAMES = ("consult-navy", "advisory-green", "board-graphite", "law-classic", "bank-burgundy", "ir-blue", "keynote-dark", "risk-slate")


class Deck:
    def __init__(self, style, company="Название компании", footer=True, label=""):
        self.S = dict(style)
        self.label = label                       # подпись мотива ticker: «Совет директоров · 18.12.2026»
        self.S.setdefault("accent_ink", "FFFFFF")
        self.S.setdefault("mono", self.S["body"])
        self.S.setdefault("head_scale", 1.0)
        self.S.setdefault("head_bold", False)
        for k, v in (("good", "1E8E5A"), ("warn", "D99A00"), ("bad", "C8362D")): self.S.setdefault(k, v)
        self.S["tint"] = mix(self.S["accent"], self.S["bg"], 0.86)
        self.company, self.footer = company, footer
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(W), Inches(H)
        self._theme()
        self._layout()
        self.n = 0
        self.section = ""

    # ---------- тема и макет ----------
    def _theme(self):
        S = self.S
        part = next(p for p in self.prs.slide_master.part.package.iter_parts() if p.partname.endswith("theme1.xml"))
        root = etree.fromstring(part.blob)
        a = "http://schemas.openxmlformats.org/drawingml/2006/main"
        cs = root.find(f".//{{{a}}}clrScheme")
        cs.set("name", "Reference")
        values = dict(dk1=S["ink"], lt1="FFFFFF", dk2=S["ink"], lt2=S["bg"], accent1=S["accent"], accent2=mix(S["accent"], S["ink"], .45),
                      accent3=S["muted"], accent4=mix(S["accent"], "FFFFFF", .45), accent5=S["line"], accent6=mix(S["muted"], "FFFFFF", .4),
                      hlink=S["accent"], folHlink=S["muted"])
        for c in cs:
            name = etree.QName(c).localname
            for k in list(c): c.remove(k)
            etree.SubElement(c, f"{{{a}}}srgbClr", val=values[name])
        fs = root.find(f".//{{{a}}}fontScheme")
        fs.set("name", "Reference")
        fs.find(f"{{{a}}}majorFont/{{{a}}}latin").set("typeface", S["head"])
        fs.find(f"{{{a}}}minorFont/{{{a}}}latin").set("typeface", S["body"])
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    def _layout(self):
        """Макет «Только заголовок»: заголовок в одном и том же месте на всех слайдах."""
        S = self.S
        self.lay = self.prs.slide_layouts[5]
        for lay in (self.lay, self.prs.slide_master):
            for ph in lay.placeholders:
                if ph.placeholder_format.type is not None and "TITLE" in str(ph.placeholder_format.type):
                    ph.left, ph.top, ph.width, ph.height = Inches(M + self._shift()), Inches(0.55), Inches(W - 2 * M - self._shift()), Inches(1.0)
        bg = self.prs.slide_master.background.fill
        bg.solid(); bg.fore_color.rgb = rgb(S["bg"])

    def _shift(self):
        return 0.55 if self.S["motif"] == "rail" else 0.0

    # ---------- примитивы ----------
    def slide(self, title=None, size=30, decor=True):
        s = self.prs.slides.add_slide(self.lay)
        self.n += 1
        ttl = s.shapes.title
        if title is None:
            ttl._element.getparent().remove(ttl._element)
        else:
            self.title_text(ttl, title, size)
        if decor: self.decor(s)
        motion.transition(s, self.S["transition"], dur=0.6 if self.S["transition"] == "fade" else 0.7)
        return s

    def title_text(self, shape, text, size=30, color=None):
        S = self.S
        tf = shape.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, side, 0)
        tf.text = text
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = 0.95
        r = p.runs[0]
        r.font.size = Pt(round(size * S["head_scale"]))
        r.font.name = S["head"]
        r.font.bold = S["head_bold"]
        r.font.color.rgb = rgb(color or S["ink"])

    def box(self, s, x, y, w, h, fill=None, line=None, radius=None, shape=None, lw=0.75, name=None):
        S = self.S
        r = S["radius"] if radius is None else radius
        kind = shape or (MSO_SHAPE.ROUNDED_RECTANGLE if r else MSO_SHAPE.RECTANGLE)
        sh = s.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
        if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
            sh.adjustments[0] = min(0.5, r / max(0.01, min(w, h)))
        if fill: sh.fill.solid(); sh.fill.fore_color.rgb = rgb(fill)
        else: sh.fill.background()
        if line: sh.line.color.rgb = rgb(line); sh.line.width = Pt(lw)
        else: sh.line.fill.background()
        sh.shadow.inherit = False
        if name: sh.name = name
        sh.text_frame.text = ""
        return sh

    def text(self, s, x, y, w, h, text, size=16, color=None, font=None, bold=False, align="l", anchor="t",
             spacing=1.1, after=0, name=None, italic=False):
        """Текстовое поле. text: строка или список абзацев; абзац может быть (текст, {size, color, bold, font})."""
        S = self.S
        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        if name: tb.name = name
        tf = tb.text_frame
        tf.word_wrap = True
        for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, side, 0)
        tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
        items = text if isinstance(text, list) else [text]
        for i, item in enumerate(items):
            t, o = (item if isinstance(item, tuple) else (item, {}))
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
            p.line_spacing = o.get("spacing", spacing)
            p.space_after = Pt(o.get("after", after))
            r = p.add_run()
            r.text = t
            f = r.font
            f.size = Pt(o.get("size", size))
            f.name = o.get("font", font or S["body"])
            f.bold = o.get("bold", bold)
            f.italic = o.get("italic", italic)
            f.color.rgb = rgb(o.get("color", color or S["ink"]))
        return tb

    def line(self, s, x1, y1, x2, y2, color=None, width=1.0, dash=False, name=None):
        ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        ln.line.color.rgb = rgb(color or self.S["line"])
        ln.line.width = Pt(width)
        if dash: ln.line.dash_style = 4
        if name: ln.name = name
        return ln

    def fit(self, text, width, lines, size):
        """Кегль заголовка, при котором текст влезает в lines строк шириной width дюймов (оценка по средней ширине буквы)."""
        k = 0.62 if "Unbounded" in self.S["head"] else 0.42 if "Oswald" in self.S["head"] else 0.5
        while size > 18:
            pt = size * self.S["head_scale"]
            per_line = max(1, int(width * 72 / (pt * k)))
            words, n, cur = text.split(), 1, 0
            for w_ in words:
                if cur and cur + 1 + len(w_) > per_line: n += 1; cur = len(w_)
                else: cur += (1 if cur else 0) + len(w_)
            if n <= lines: return size
            size -= 2
        return size

    def head(self, size):
        return dict(font=self.S["head"], size=round(size * self.S["head_scale"]), bold=self.S["head_bold"])

    def photo(self, s, x, y, w, h, label="Фото", radius=None):
        """Место под фотографию: серая плашка с подписью. Замени на картинку через «Изменить рисунок»."""
        S = self.S
        b = self.box(s, x, y, w, h, fill=mix(S["line"], S["bg"], .35), radius=radius, name="Место для фото")
        tf = b.text_frame
        tf.text = label
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.runs[0]; r.font.size = Pt(12); r.font.name = S["body"]; r.font.color.rgb = rgb(S["muted"])
        return b

    # ---------- мотив и подвал ----------
    def decor(self, s, dark=False):
        S, m = self.S, self.S["motif"]
        ink = S["muted"]
        if m == "rule":
            self.box(s, M, 0.38, 0.6, 0.06, fill=S["accent"], radius=0)
        elif m == "arc":
            o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(W - 2.4), Inches(-1.6), Inches(3.6), Inches(3.6))
            o.fill.background(); o.line.color.rgb = rgb(S["accent"]); o.line.width = Pt(1.25); o.name = "Мотив: дуга"
        elif m == "diagonal":
            p = s.shapes.add_shape(MSO_SHAPE.PARALLELOGRAM, Inches(W - 1.9), Inches(0), Inches(2.6), Inches(0.32))
            p.fill.solid(); p.fill.fore_color.rgb = rgb(S["accent"]); p.line.fill.background(); p.name = "Мотив: срез"
        elif m == "circles":
            for (x, y, d, t) in ((W - 1.7, -0.7, 2.2, .80), (W - 0.75, 0.75, 1.0, .65)):
                o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
                o.fill.solid(); o.fill.fore_color.rgb = rgb(mix(S["accent"], S["bg"], t)); o.line.fill.background(); o.name = "Мотив: круг"
        elif m == "bar":
            self.box(s, 0, 0, 0.32, 1.55, fill=S["accent"], radius=0, name="Мотив: брусок")
        elif m == "dots":
            for i in range(6):
                for j in range(3):
                    o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(W - 1.75 + i * 0.22), Inches(0.42 + j * 0.22), Inches(0.06), Inches(0.06))
                    o.fill.solid(); o.fill.fore_color.rgb = rgb(S["accent"] if (i + j) % 5 == 0 else S["line"]); o.line.fill.background()
        elif m == "frame":
            f = self.box(s, 0.28, 0.28, W - 0.56, H - 0.56, line=S["line"], radius=0, name="Мотив: рамка")
        elif m == "gradient":
            g = self.box(s, 0, 0, W, 0.16, radius=0, name="Мотив: полоса")
            g.fill.gradient(); g.fill.gradient_angle = 0
            st = g.fill.gradient_stops
            st[0].color.rgb = rgb(S["accent"]); st[1].color.rgb = rgb(mix(S["accent"], "FFFFFF", .7))
        elif m == "rail":
            self.box(s, 0, 0, 0.62, H, fill=S["accent"], radius=0, name="Мотив: рельс")
            if self.section:
                t = self.text(s, -2.85, 3.45, 6.3, 0.4, self.section.upper(), 11, "FFFFFF", bold=True, align="c", anchor="m")
                t.rotation = 270
        elif m == "swiss":
            self.line(s, M, 0.36, W - M, 0.36, S["ink"], 1.5)
            self.text(s, W - M - 1.0, 0.44, 1.0, 0.3, f"{self.n:02d}", 11, S["accent"], bold=True, align="r")
        elif m == "blob":
            o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(W - 2.2), Inches(H - 1.6), Inches(3.4), Inches(3.4))
            o.fill.solid(); o.fill.fore_color.rgb = rgb(S["tint"]); o.line.fill.background(); o.name = "Мотив: пятно"
        elif m == "titlebar":                                    # планка слева от заголовка
            self.box(s, M - 0.3, 0.6, 0.09, 0.62, fill=S["accent"], radius=0, name="Мотив: планка")
        elif m == "topline":                                     # волосяная линия под заголовком, начало в акценте
            self.line(s, M, 1.62, W - M, 1.62, S["line"], 0.75, name="Мотив: линия")
            self.box(s, M, 1.598, 1.1, 0.045, fill=S["accent"], radius=0, name="Мотив: начало линии")
        elif m == "corner":                                      # квадрат в углу и линия под заголовком
            self.box(s, 0, 0, 0.36, 0.36, fill=S["accent"], radius=0, name="Мотив: угол")
            self.line(s, M, 1.62, W - M, 1.62, S["line"], 0.75, name="Мотив: линия")
        elif m == "doublerule":                                  # двойная линия, как в юридических документах
            self.line(s, M, 1.6, W - M, 1.6, S["ink"], 1.0, name="Мотив: линия")
            self.line(s, M, 1.66, W - M, 1.66, S["ink"], 0.5, name="Мотив: линия")
        elif m == "band":                                        # лента по верхнему краю
            self.box(s, 0, 0, W, 0.16, fill=S["accent"], radius=0, name="Мотив: лента")
            self.line(s, M, 1.62, W - M, 1.62, S["line"], 0.75, name="Мотив: линия")
        elif m == "ticker":                                      # моноширинная метка над заголовком
            lab = self.label or self.company
            self.text(s, M, 0.2, 7.0, 0.3, lab.upper(), 10, S["accent"], font=S["mono"], bold=True, name="Мотив: метка")
            self.line(s, M, 1.62, W - M, 1.62, S["line"], 0.75, name="Мотив: линия")
        if self.footer:
            x0 = M + self._shift()
            self.text(s, x0, 6.98, 6, 0.3, self.company, 10, ink)
            if m != "swiss":
                self.text(s, W - M - 1.0, 6.98, 1.0, 0.3, str(self.n), 10, ink, align="r")

    # ---------- макеты ----------
    def cover(self, title, subtitle, meta, kicker=None, photo=True):
        """Обложка: крупный заголовок, подзаголовок, кому и когда; справа место под фото или знак мотива."""
        S = self.S
        s = self.slide(title=None, decor=False)
        motion.transition(s, "fade", dur=0.8)
        m = S["motif"]
        x0 = M + (0.4 if m == "rail" else 0)
        if m == "rail": self.box(s, 0, 0, 0.62, H, fill=S["accent"], radius=0)
        if m == "frame": self.box(s, 0.28, 0.28, W - 0.56, H - 0.56, line=S["line"], radius=0)
        if m == "gradient":
            g = self.box(s, 0, 0, W, H, radius=0); g.fill.gradient(); g.fill.gradient_angle = 315
            g.fill.gradient_stops[0].color.rgb = rgb(S["bg"]); g.fill.gradient_stops[1].color.rgb = rgb(mix(S["accent"], "FFFFFF", .82))
        tw = 7.2 if photo else 10.5
        if photo:
            px = 8.35
            if m == "diagonal":
                p = s.shapes.add_shape(MSO_SHAPE.PARALLELOGRAM, Inches(px - 0.6), Inches(0), Inches(W - px + 0.6), Inches(H))
                p.fill.solid(); p.fill.fore_color.rgb = rgb(mix(S["line"], S["bg"], .35)); p.line.fill.background(); p.name = "Место для фото"
                p.adjustments[0] = 0.18
                a = s.shapes.add_shape(MSO_SHAPE.PARALLELOGRAM, Inches(px - 1.25), Inches(H - 1.1), Inches(1.6), Inches(1.1))
                a.fill.solid(); a.fill.fore_color.rgb = rgb(S["accent"]); a.line.fill.background(); a.adjustments[0] = 0.45
            elif m in ("circles", "blob"):
                o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(px), Inches(1.2), Inches(5.0), Inches(5.0))
                o.fill.solid(); o.fill.fore_color.rgb = rgb(mix(S["line"], S["bg"], .2)); o.line.fill.background(); o.name = "Место для фото"
                o2 = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(px - 0.45), Inches(4.7), Inches(1.5), Inches(1.5))
                o2.fill.solid(); o2.fill.fore_color.rgb = rgb(S["accent"]); o2.line.fill.background()
            elif m == "arc":
                self.photo(s, px, 0, W - px, H, radius=0)
                o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(px - 1.1), Inches(3.9), Inches(2.6), Inches(2.6))
                o.fill.background(); o.line.color.rgb = rgb(S["accent"]); o.line.width = Pt(1.5)
            else:
                inset = 0.28 if m == "frame" else 0
                self.photo(s, px, inset, W - px - inset, H - 2 * inset, radius=0)
                if m in ("rule", "swiss", "bar", "dots", "orange", "gradient"):
                    self.box(s, px, H - 0.22 - inset, 1.6, 0.22, fill=S["accent"], radius=0)
        if m == "bar": self.box(s, 0, 0, 0.32, H, fill=S["accent"], radius=0)
        if m == "swiss": self.line(s, x0, 0.6, (8.0 if photo else W - M), 0.6, S["ink"], 1.5)
        if kicker:
            self.text(s, x0, 1.25, tw, 0.4, kicker.upper(), 12, S["accent"] if S["accent"] not in ("FFD60A",) else S["ink"], bold=True)
        t = self.text(s, x0, 1.8, tw, 3.0, title, **self.head(self.fit(title, tw, 3, 48)), color=S["ink"], spacing=0.95, anchor="t", name="Заголовок")
        self.text(s, x0, 4.75, tw - 0.4, 0.9, subtitle, 20, S["muted"], spacing=1.15)
        self.line(s, x0, 6.15, x0 + 0.9, 6.15, S["accent"], 2.5)
        self.text(s, x0, 6.3, tw, 0.4, meta, 13, S["muted"])
        return s

    def divider(self, number, title, note=""):
        """Пауза между разделами: номер раздела крупно, название, одна строка пояснения."""
        S = self.S
        self.section = title
        s = self.slide(title=None, decor=False)
        dark = S["motif"] in ("swiss", "mono-yellow")
        self.box(s, 0, 0, W, H, fill=S["tint"] if S["motif"] != "bar" else S["accent"], radius=0)
        col = S["ink"] if S["motif"] == "bar" else S["accent"]
        self.text(s, M + 0.2, 1.2, 6, 3.0, f"{number:02d}", **self.head(180), color=col, spacing=0.85)
        self.text(s, M + 0.2, 4.35, 10, 1.2, title, **self.head(44), color=S["ink"])
        if note: self.text(s, M + 0.2, 5.55, 9, 0.8, note, 18, S["muted"] if S["motif"] != "bar" else S["ink"])
        return s

    def agenda(self, items, title="О чём поговорим"):
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        rows = len(items)
        h = min(0.95, (BOTTOM - TOP) / rows)
        shapes = []
        for i, it in enumerate(items):
            y = TOP + i * h
            n = self.text(s, x0, y, 0.9, h, f"{i + 1:02d}", **self.head(26), color=S["accent"] if S["accent"] != "FFD60A" else S["ink"], anchor="m")
            t = self.text(s, x0 + 1.1, y, 7.5, h, it if isinstance(it, str) else it[0], 22, S["ink"], anchor="m")
            if not isinstance(it, str):
                self.text(s, x0 + 8.0, y, W - M - x0 - 8.0, h, it[1], 14, S["muted"], anchor="m", align="r")
            self.line(s, x0, y + h, W - M, y + h, S["line"], 0.75)
            shapes.append(t)
        motion.cascade(s, shapes, "fade_in", step=0.08, dur=0.4)
        return s

    def numbers(self, title, items, note=None):
        """3–4 большие цифры с подписями. Первая цифра в акценте, остальные в цвете текста."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        n = len(items)
        gap = 0.35
        w = (W - M - x0 - gap * (n - 1)) / n
        shapes = []
        for i, (v, lab) in enumerate(items):
            x = x0 + i * (w + gap)
            if S["motif"] in ("cards", "circles", "blob", "gradient"):
                self.box(s, x, TOP + 0.2, w, 3.6, fill=S["card"])
                pad = 0.35
            else:
                self.line(s, x, TOP + 0.2, x + w, TOP + 0.2, S["ink"] if i == 0 else S["line"], 1.5)
                pad = 0
            col = S["accent"] if (i == 0 and S["accent"] != "FFD60A") else S["ink"]
            v_ = self.text(s, x + pad, TOP + 0.55, w - 2 * pad, 1.6, v, **self.head(self.fit(v, w - 2 * pad, 1, 60 if n <= 3 else 50)), color=col, anchor="b", spacing=0.9)
            self.text(s, x + pad, TOP + 2.35, w - 2 * pad, 1.2, lab, 16, S["muted"], spacing=1.15)
            shapes.append(v_)
            if S["accent"] == "FFD60A" and i == 0:
                self.box(s, x + pad, TOP + 2.2, 0.9, 0.09, fill=S["accent"], radius=0)
        if note: self.text(s, x0, 6.15, W - M - x0, 0.5, note, 13, S["muted"])
        motion.cascade(s, shapes, "zoom_in", step=0.12, dur=0.5)
        return s

    def cards(self, title, items, cols=3, numbered=True, icon=False):
        """Сетка карточек: заголовок карточки и 1–2 строки текста. items: [(заголовок, текст)]."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        rows = -(-len(items) // cols)
        gap = 0.3
        w = (W - M - x0 - gap * (cols - 1)) / cols
        h = (BOTTOM - TOP - gap * (rows - 1)) / rows
        shapes = []
        for i, (t, d) in enumerate(items):
            x, y = x0 + (i % cols) * (w + gap), TOP + (i // cols) * (h + gap)
            card = self.box(s, x, y, w, h, fill=S["card"], line=None if S["card"] != "FFFFFF" or S["bg"] != "FFFFFF" else S["line"])
            pad = 0.3
            ty = y + pad
            if numbered or icon:
                if icon:
                    c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + pad), Inches(ty), Inches(0.5), Inches(0.5))
                    c.fill.solid(); c.fill.fore_color.rgb = rgb(S["accent"]); c.line.fill.background()
                    c.text_frame.text = str(i + 1)
                    r = c.text_frame.paragraphs[0].runs[0]; r.font.size = Pt(13); r.font.bold = True; r.font.color.rgb = rgb(S["accent_ink"]); r.font.name = S["body"]
                    c.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
                else:
                    self.text(s, x + pad, ty, 1.2, 0.4, f"{i + 1:02d}", 13, S["accent"] if S["accent"] != "FFD60A" else S["muted"], bold=True, font=S["mono"])
                ty += 0.65
            self.text(s, x + pad, ty, w - 2 * pad, 0.8, t, **self.head(19), color=S["ink"], spacing=1.0)
            self.text(s, x + pad, ty + (0.75 if h > 2.2 else 0.6), w - 2 * pad, h - (ty - y) - 0.9, d, 14, S["muted"], spacing=1.2)
            shapes.append(card)
        motion.cascade(s, shapes, "float_in", step=0.1, dur=0.45)
        return s

    def process(self, title, steps, note=None):
        """Шаги слева направо: кружок с номером на общей линии, под ним название и срок."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        n = len(steps)
        w = (W - M - x0) / n
        y = TOP + 1.0
        ln = self.line(s, x0 + w / 2, y + 0.3, x0 + w * (n - 0.5), y + 0.3, S["line"], 2, name="Линия шагов")
        t = motion.Timeline(s)
        t.add(ln, "wipe_in", "after", dur=0.6)
        for i, (name, desc, when) in enumerate(steps):
            cx = x0 + i * w + w / 2
            c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.3), Inches(y), Inches(0.6), Inches(0.6))
            fill = S["accent"] if i == n - 1 else S["bg"]
            c.fill.solid(); c.fill.fore_color.rgb = rgb(fill)
            c.line.color.rgb = rgb(S["accent"] if S["accent"] != "FFD60A" else S["ink"]); c.line.width = Pt(2)
            c.text_frame.text = str(i + 1)
            p = c.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            r = p.runs[0]; r.font.size = Pt(14); r.font.bold = True; r.font.name = S["body"]
            r.font.color.rgb = rgb(S["accent_ink"] if i == n - 1 else S["ink"])
            when_ = self.text(s, cx - w / 2 + 0.1, y + 0.85, w - 0.2, 0.35, when, 12, S["accent"] if S["accent"] != "FFD60A" else S["muted"], bold=True, align="c", font=S["mono"])
            nm = self.text(s, cx - w / 2 + 0.1, y + 1.25, w - 0.2, 0.75, name, **self.head(18), color=S["ink"], align="c", spacing=1.0)
            self.text(s, cx - w / 2 + 0.15, y + 2.05, w - 0.3, 1.8, desc, 13, S["muted"], align="c", spacing=1.2)
            t.add(c, "zoom_in", "after" if i == 0 else "after", dur=0.3)
            t.add(nm, "fade_in", "with", dur=0.3)
        t.save()
        if note: self.text(s, x0, 6.15, W - M - x0, 0.5, note, 13, S["muted"])
        return s

    def chart(self, title, categories, series, kind="bar", takeaway=None, unit="", highlight=-1, number_format='0'):
        """Родной график слева, вывод справа. series: [(имя, [значения])]. Подписи прямо на графике."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        cd = CategoryChartData(number_format=number_format)
        cd.categories = categories
        for name, vals in series: cd.add_series(name, vals)
        kinds = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS, "hbar": XL_CHART_TYPE.BAR_CLUSTERED,
                 "stack": XL_CHART_TYPE.COLUMN_STACKED, "donut": XL_CHART_TYPE.DOUGHNUT}
        cw = 8.2 if takeaway else W - M - x0
        gf = s.shapes.add_chart(kinds[kind], Inches(x0), Inches(TOP), Inches(cw), Inches(BOTTOM - TOP), cd)
        gf.name = "График"
        ch = gf.chart
        ch.font.name = S["body"]; ch.font.size = Pt(12); ch.font.color.rgb = rgb(S["muted"])
        ch.has_title = False
        ch.has_legend = len(series) > 1 or kind == "donut"
        if ch.has_legend:
            ch.legend.position = XL_LEGEND_POSITION.TOP; ch.legend.include_in_layout = False
            ch.legend.font.size = Pt(12)
        plot = ch.plots[0]
        greys = [S["accent"], mix(S["muted"], S["bg"], .35), mix(S["muted"], S["bg"], .6), mix(S["accent"], S["bg"], .5)]
        if kind != "donut":
            va, ca = ch.value_axis, ch.category_axis
            va.visible = False
            va.has_major_gridlines = False
            ca.format.line.color.rgb = rgb(S["line"])
            ca.tick_labels.font.size = Pt(12)
            ca.has_major_gridlines = False
            if kind in ("bar", "hbar", "stack"):
                plot.gap_width = 55
                if kind == "stack": plot.overlap = 100
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.size = Pt(12); dl.font.color.rgb = rgb(S["ink"]); dl.number_format = number_format + (f'" {unit}"' if unit else ""); dl.number_format_is_linked = False
        if kind in ("bar", "hbar"): dl.position = XL_LABEL_POSITION.OUTSIDE_END
        if kind == "line": dl.position = XL_LABEL_POSITION.ABOVE
        for i, ser in enumerate(plot.series):
            if kind == "donut":
                for j, pt in enumerate(ser.points):
                    pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(greys[j % len(greys)])
                continue
            last = i == len(series) - 1                      # акцент на последнем ряду: «наш», «этот год», «после»
            col = S["accent"] if last and len(series) > 1 else greys[1 + i % 3] if len(series) > 1 else mix(S["muted"], S["bg"], .55)
            if kind == "line":
                lc = S["accent"] if last else col
                ser.format.line.color.rgb = rgb(lc); ser.format.line.width = Pt(2.75 if last else 2)
                ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = rgb(lc)
                ser.marker.format.line.fill.background(); ser.smooth = False
            else:
                ser.format.fill.solid(); ser.format.fill.fore_color.rgb = rgb(col if len(series) > 1 else mix(S["muted"], S["bg"], .55))
                if len(series) == 1:
                    pt = ser.points[highlight % len(categories)]
                    pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(S["accent"])
        if takeaway:
            tx = x0 + cw + 0.5
            big, small = takeaway
            self.line(s, tx, TOP + 0.3, tx, BOTTOM - 0.3, S["line"], 1)
            col = S["accent"] if S["accent"] != "FFD60A" else S["ink"]
            self.text(s, tx + 0.35, TOP + 0.6, W - M - tx - 0.35, 1.6, big, **self.head(54), color=col, anchor="b", spacing=0.9)
            self.text(s, tx + 0.35, TOP + 2.35, W - M - tx - 0.35, 2.6, small, 15, S["muted"], spacing=1.2)
        if kind in ("bar", "hbar", "stack", "line"):
            motion.chart_by_category(s, gf)
        return s

    def table(self, title, header, rows, highlight=None, widths=None, note=None):
        """Таблица сравнения. highlight: номер столбца, который выделить (рекомендуемый вариант)."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        tw = W - M - x0
        rh = min(0.62, (BOTTOM - TOP - 0.3) / (len(rows) + 1))
        gf = s.shapes.add_table(len(rows) + 1, len(header), Inches(x0), Inches(TOP), Inches(tw), Inches(rh * (len(rows) + 1)))
        gf.name = "Таблица"
        tbl = gf.table
        tblPr = tbl._tbl.tblPr
        for k in ("bandRow", "firstRow"): tblPr.set(k, "0")
        style = tblPr.find(qn("a:tableStyleId"))
        if style is not None: style.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"     # «Без стиля, сетка таблицы»
        widths = widths or [2.2] + [1] * (len(header) - 1)
        for j, wv in enumerate(widths): tbl.columns[j].width = Inches(tw * wv / sum(widths))
        for i in range(len(rows) + 1):
            tbl.rows[i].height = Inches(rh)
            for j in range(len(header)):
                c = tbl.cell(i, j)
                val = header[j] if i == 0 else rows[i - 1][j]
                c.text = str(val)
                c.margin_left = c.margin_right = Inches(0.12); c.margin_top = c.margin_bottom = Inches(0.04)
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = c.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
                r = p.runs[0] if p.runs else p.add_run()
                r.font.name = S["body"]; r.font.size = Pt(14 if i else 13)
                r.font.bold = i == 0 or (highlight == j and i > 0 and False)
                hl = highlight is not None and j == highlight
                r.font.color.rgb = rgb((S["accent_ink"] if hl else S["muted"]) if i == 0 else S["ink"])
                c.fill.solid()
                c.fill.fore_color.rgb = rgb((S["accent"] if hl else S["bg"]) if i == 0 else (S["tint"] if hl else S["bg"]))
                tc = c._tc.get_or_add_tcPr()
                for edge in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                    ln = etree.SubElement(tc, qn(edge), w=str(Pt(1 if edge == "a:lnB" else 0)))
                    if edge == "a:lnB":
                        sf = etree.SubElement(ln, qn("a:solidFill")); etree.SubElement(sf, qn("a:srgbClr"), val=S["ink"] if i == 0 else S["line"])
                    else:
                        etree.SubElement(ln, qn("a:noFill"))
                # порядок: lnL lnR lnT lnB должен идти до заливки
                fill = tc.find(qn("a:solidFill"))
                if fill is not None: tc.remove(fill); tc.append(fill)
        if note: self.text(s, x0, BOTTOM - 0.2, tw, 0.5, note, 13, S["muted"])
        return s

    def case(self, title, client, task, solution, results):
        """Кейс клиента: слева задача и решение, справа 2–3 результата цифрами."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        self.text(s, x0, TOP, 6.6, 0.35, client.upper(), 12, S["accent"] if S["accent"] != "FFD60A" else S["muted"], bold=True)
        self.text(s, x0, TOP + 0.5, 6.4, 2.0, [("Задача", dict(bold=True, size=15, color=S["ink"], after=4)), (task, dict(size=15, color=S["muted"], after=14)),
                                                ("Что сделали", dict(bold=True, size=15, color=S["ink"], after=4)), (solution, dict(size=15, color=S["muted"]))], spacing=1.2)
        rx = x0 + 7.1
        rw = W - M - rx
        h = (BOTTOM - TOP) / len(results)
        shapes = []
        for i, (v, lab) in enumerate(results):
            y = TOP + i * h
            b = self.box(s, rx, y + 0.06, rw, h - 0.12, fill=S["accent"] if i == 0 else S["card"])
            colv = S["accent_ink"] if i == 0 else S["ink"]
            self.text(s, rx + 0.35, y + 0.15, 2.4, h - 0.3, v, **self.head(40), color=colv, anchor="m")
            self.text(s, rx + 2.8, y + 0.15, rw - 3.1, h - 0.3, lab, 14, S["accent_ink"] if i == 0 else S["muted"], anchor="m", spacing=1.15)
            shapes.append(b)
        motion.cascade(s, shapes, "wipe_in", step=0.15, dur=0.45)
        return s

    def quote(self, text, author, role=""):
        """Пауза: цитата клиента на весь слайд."""
        S = self.S
        s = self.slide(title=None, decor=False)
        self.box(s, 0, 0, W, H, fill=S["card"] if S["card"] != "FFFFFF" else S["tint"], radius=0)
        col = S["accent"] if S["accent"] != "FFD60A" else S["ink"]
        self.text(s, M + 0.3, 0.1, 2, 1.6, "«", font=S["head"], size=110, bold=S["head_bold"], color=col)
        self.text(s, M + 0.3, 2.3, 10.6, 3.0, text, **self.head(self.fit(text, 10.6, 4, 32)), color=S["ink"], spacing=1.1)
        self.line(s, M + 0.3, 5.6, M + 1.2, 5.6, col, 2.5)
        self.text(s, M + 0.3, 5.75, 10, 0.9, [(author, dict(bold=True, size=16)), (role, dict(size=14, color=S["muted"]))])
        return s

    def big(self, value, text, sub=""):
        """Пауза: одна цифра на пол-экрана и одна фраза."""
        S = self.S
        s = self.slide(title=None, decor=False)
        col = S["accent"] if S["accent"] != "FFD60A" else S["ink"]
        if S["accent"] == "FFD60A": self.box(s, 0, 0, W, H, fill=S["accent"], radius=0)
        v = self.text(s, M + 0.2, 0.7, W - 2 * M, 3.8, value, **self.head(200), color=col, anchor="b", spacing=0.85, name="!!Цифра")
        self.text(s, M + 0.3, 4.75, 9.5, 1.2, text, **self.head(30), color=S["ink"], spacing=1.05)
        if sub: self.text(s, M + 0.3, 6.0, 9.5, 0.6, sub, 15, S["muted"] if S["accent"] != "FFD60A" else S["ink"])
        motion.Timeline(s).add(v, "zoom_in", "after", dur=0.6).save()
        return s

    def split(self, title, paragraphs, bullets=(), photo_label="Фото", right=True):
        """Текст и фото пополам. paragraphs: вводный абзац; bullets: 3–4 коротких пункта."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        half = (W - M - x0) / 2
        px = x0 + half + 0.3 if right else x0
        tx = x0 if right else x0 + half + 0.3
        self.photo(s, px, TOP, half - 0.3, BOTTOM - TOP, photo_label)
        self.text(s, tx, TOP, half - 0.4, 1.6, paragraphs, 17, S["ink"], spacing=1.25)
        y = TOP + 1.9
        for b in bullets:
            self.box(s, tx, y + 0.12, 0.12, 0.12, fill=S["accent"], radius=0 if not S["radius"] else 0.06)
            self.text(s, tx + 0.35, y, half - 0.75, 0.75, b, 15, S["muted"], spacing=1.15)
            y += 0.8
        return s

    def timeline(self, title, items):
        """Хронология: годы на горизонтальной оси, события над и под осью по очереди."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        n = len(items)
        w = (W - M - x0) / n
        y = TOP + 2.35
        ax = self.line(s, x0, y, W - M, y, S["ink"], 1.5, name="Ось")
        t = motion.Timeline(s); t.add(ax, "wipe_in", "after", dur=0.7)
        for i, (year, what) in enumerate(items):
            cx = x0 + i * w + 0.1
            up = i % 2 == 0
            d = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx), Inches(y - 0.1), Inches(0.2), Inches(0.2))
            d.fill.solid(); d.fill.fore_color.rgb = rgb(S["accent"] if i == n - 1 else S["ink"]); d.line.fill.background()
            col = S["accent"] if S["accent"] != "FFD60A" else S["ink"]
            ty = y - 1.95 if up else y + 0.4
            yr = self.text(s, cx, ty, w + 0.6, 0.6, year, **self.head(26), color=col)
            self.text(s, cx, ty + 0.62, w + 0.4, 1.0, what, 13, S["muted"], spacing=1.15)
            self.line(s, cx + 0.1, y - (0.35 if up else -0.1), cx + 0.1, y + (-0.1 if up else 0.35), S["line"], 1)
            t.add(yr, "fade_in", "after", dur=0.3)
        t.save()
        return s

    def team(self, title, people):
        """Команда: круг с инициалами вместо фото, имя, роль. people: [(имя, роль)]."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        n = len(people)
        w = (W - M - x0) / n
        shapes = []
        for i, (name, role) in enumerate(people):
            cx = x0 + i * w + w / 2
            d = 1.9
            c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(TOP + 0.3), Inches(d), Inches(d))
            c.fill.solid(); c.fill.fore_color.rgb = rgb(mix(S["line"], S["bg"], .2)); c.line.fill.background(); c.name = "Место для фото"
            ini = "".join(x[0] for x in name.split()[:2])
            c.text_frame.text = ini
            p = c.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            r = p.runs[0]; r.font.size = Pt(30); r.font.name = S["head"]; r.font.color.rgb = rgb(S["muted"])
            self.text(s, cx - w / 2 + 0.1, TOP + 2.5, w - 0.2, 0.5, name, **self.head(18), color=S["ink"], align="c")
            self.text(s, cx - w / 2 + 0.15, TOP + 3.0, w - 0.3, 1.2, role, 13, S["muted"], align="c", spacing=1.15)
            shapes.append(c)
        motion.cascade(s, shapes, "zoom_in", step=0.1, dur=0.4)
        return s

    def pricing(self, title, tiers, featured=1):
        """Тарифы или пакеты услуг. tiers: [(название, цена, подпись к цене, [пункты])]."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        n = len(tiers)
        gap = 0.3
        w = (W - M - x0 - gap * (n - 1)) / n
        shapes = []
        for i, (name, price, per, feats) in enumerate(tiers):
            x = x0 + i * (w + gap)
            f = i == featured
            b = self.box(s, x, TOP, w, BOTTOM - TOP, fill=S["accent"] if f else S["card"],
                         line=None if (f or S["card"] != S["bg"]) else S["line"])
            ink = S["accent_ink"] if f else S["ink"]
            mut = S["accent_ink"] if f else S["muted"]
            self.text(s, x + 0.35, TOP + 0.35, w - 0.7, 0.4, name.upper(), 12, mut, bold=True)
            self.text(s, x + 0.35, TOP + 0.8, w - 0.7, 0.9, price, **self.head(36), color=ink)
            self.text(s, x + 0.35, TOP + 1.65, w - 0.7, 0.4, per, 12, mut)
            self.line(s, x + 0.35, TOP + 2.2, x + w - 0.35, TOP + 2.2, mix(ink, S["accent"] if f else S["card"], .6), 0.75)
            self.text(s, x + 0.35, TOP + 2.4, w - 0.7, 2.4, ["— " + t for t in feats], 14, ink, spacing=1.15, after=6)
            shapes.append(b)
        motion.cascade(s, shapes, "float_in", step=0.12, dur=0.5)
        return s

    def logos(self, title, count=8, note=None):
        """Клиенты и партнёры: сетка мест под логотипы."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        cols = 4
        rows = -(-count // cols)
        gap = 0.25
        w = (W - M - x0 - gap * (cols - 1)) / cols
        h = min(1.45, (BOTTOM - TOP - 0.7 - gap * (rows - 1)) / rows)
        for i in range(count):
            x, y = x0 + (i % cols) * (w + gap), TOP + (i // cols) * (h + gap)
            b = self.box(s, x, y, w, h, fill=S["card"], line=None if S["card"] != S["bg"] else S["line"], name="Место для логотипа")
            b.text_frame.text = "Логотип"
            p = b.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            r = p.runs[0]; r.font.size = Pt(12); r.font.color.rgb = rgb(S["muted"]); r.font.name = S["body"]
        if note: self.text(s, x0, BOTTOM - 0.45, W - M - x0, 0.5, note, 14, S["muted"])
        return s

    def contact(self, title, lines, cta=None):
        """Финал: что дальше, контакт, призыв."""
        S = self.S
        s = self.slide(title=None, decor=False)
        x0 = M + (0.4 if S["motif"] == "rail" else 0)
        if S["motif"] == "rail": self.box(s, 0, 0, 0.62, H, fill=S["accent"], radius=0)
        self.box(s, 0, H - 2.6, W, 2.6, fill=S["tint"], radius=0)
        self.text(s, x0, 1.0, 11.5, 2.4, title, **self.head(self.fit(title, 11.5, 2, 52)), color=S["ink"], spacing=0.95)
        if cta:
            b = self.box(s, x0, 3.55, 3.6, 0.75, fill=S["accent"], radius=0.37 if S["radius"] else 0)
            b.text_frame.text = cta
            p = b.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            r = p.runs[0]; r.font.size = Pt(16); r.font.bold = True; r.font.name = S["body"]; r.font.color.rgb = rgb(S["accent_ink"])
        cw = (W - 2 * M) / len(lines)
        for i, (k, v) in enumerate(lines):
            self.text(s, x0 + i * cw, H - 2.0, cw - 0.3, 1.4, [(k.upper(), dict(size=11, bold=True, color=S["muted"], after=6)), (v, dict(size=17, color=S["ink"]))])
        return s

    def matrix(self, title, quads, axes=("Влияние", "Срочность")):
        """Матрица 2×2. quads: 4 пары (заголовок, текст) в порядке: левый верх, правый верх, левый низ, правый низ."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift() + 0.45
        w = (W - M - x0 - 0.2) / 2
        h = (BOTTOM - TOP - 0.2) / 2
        shapes = []
        for i, (t, d) in enumerate(quads):
            x, y = x0 + (i % 2) * (w + 0.2), TOP + (i // 2) * (h + 0.2)
            hot = i == 1
            b = self.box(s, x, y, w, h, fill=S["accent"] if hot else S["card"], line=None if S["card"] != S["bg"] else S["line"])
            ink = S["accent_ink"] if hot else S["ink"]
            self.text(s, x + 0.3, y + 0.25, w - 0.6, 0.5, t, **self.head(20), color=ink)
            self.text(s, x + 0.3, y + 0.8, w - 0.6, h - 1.0, d, 14, S["accent_ink"] if hot else S["muted"], spacing=1.2)
            shapes.append(b)
        ya = self.text(s, x0 - 0.75, TOP + (BOTTOM - TOP) / 2 - 0.2, 0.4, 0.4, "", 11)
        lab = self.text(s, M + self._shift() - 1.5, TOP + (BOTTOM - TOP) / 2 - 0.18, 3.2, 0.36, axes[0] + " →", 12, S["muted"], align="c", bold=True)
        lab.rotation = 270
        self.text(s, x0, BOTTOM + 0.02, W - M - x0, 0.3, axes[1] + " →", 12, S["muted"], align="r", bold=True)
        motion.cascade(s, shapes, "fade_in", step=0.12, dur=0.4)
        return s

    def checklist(self, title, left_title, left, right_title, right):
        """Две колонки: «было / стало», «мы делаем / вы делаете», «входит / не входит»."""
        S = self.S
        s = self.slide(title)
        x0 = M + self._shift()
        w = (W - M - x0 - 0.4) / 2
        for k, (tt, items) in enumerate(((left_title, left), (right_title, right))):
            x = x0 + k * (w + 0.4)
            hot = k == 1
            b = self.box(s, x, TOP, w, BOTTOM - TOP, fill=S["tint"] if hot else S["card"], line=None if S["card"] != S["bg"] else S["line"])
            self.text(s, x + 0.35, TOP + 0.3, w - 0.7, 0.5, tt, **self.head(22), color=S["accent"] if hot and S["accent"] != "FFD60A" else S["ink"])
            y = TOP + 1.05
            for it in items:
                mark = "✓" if hot else "—"
                self.text(s, x + 0.35, y, 0.4, 0.5, mark, 16, S["accent"] if hot and S["accent"] != "FFD60A" else S["muted"], bold=True)
                self.text(s, x + 0.8, y, w - 1.15, 0.7, it, 15, S["ink"] if hot else S["muted"], spacing=1.15)
                y += 0.72
            if hot:
                motion.Timeline(s).add(b, "wipe_in", "after", dur=0.5).save()
        return s

    def save(self, path):
        for sl in self.prs.slides:                   # без стилей темы: никаких теней и чужих контуров
            for st in list(sl._element.iter(qn("p:style"))):
                st.getparent().remove(st)
        self.prs.core_properties.title = ""
        self.prs.core_properties.author = "pptx-reference-library"
        self.prs.save(path)
        return path
