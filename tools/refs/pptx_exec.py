"""Слайды для руководителей поверх pptx_kit: то, из чего собирают презентации совету директоров, инвесторам,
клиентам консалтинга, юристов и инвестбанков.

    import sys; sys.path.insert(0, "pptx-reference-library/tools/refs")
    from pptx_kit import STYLES
    from pptx_exec import ExecDeck
    d = ExecDeck(STYLES["consult-navy"], company="…", sections=["Ситуация", "Варианты", "Решение", "План"],
                 confidential="Конфиденциально")
    d.cover("Рост за счёт сервиса: план на 2027–2029 годы", "Стратегическая сессия правления", "Ташкент · 18 декабря 2026")
    d.summary("Рекомендуем вариант Б: он даёт больше EBITDA при том же капексе", [("…", "…"), ("…", "…"), ("…", "…")])
    d.divider(1, "Ситуация")                                  # трекер разделов переключится сам
    d.waterfall("EBITDA растёт на 1,0 млрд сум, главный вклад даёт цена",
                [("2025", 4.1, "total"), ("Цена", 0.8), ("Объём", 0.6), ("Себестоимость", -0.4), ("2026", None, "total")],
                unit="млрд сум", source="Финансовая модель, лист «Мост»")
    d.save("board.pptx")

Общие параметры каждого слайда этого набора:
    source="…"    строка «Источник: …» внизу слева;
    so_what="…"   плашка вывода внизу слайда;
    sticker="…"   метка в правом верхнем углу: «Предварительно», «Для обсуждения», «Черновик»;
    exhibit="…"   подпись «Рис. N. …» над рисунком, номер ставится сам.

Стили для руководителей лежат в pptx_kit.STYLES: consult-navy, advisory-green, board-graphite, law-classic, bank-burgundy,
ir-blue, keynote-dark, risk-slate. Подходят и светлые стили базы.
Цифры, имена и компании даёт пользователь; чего нет, ставь «[ЗАГЛУШКА: …]».
"""
import math, pathlib, re, sys
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
from lxml import etree
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from pptx_kit import Deck, STYLES, W, H, M, TOP, BOTTOM, rgb, mix, motion

SRC_Y = 6.55          # строка источника
SOWHAT_Y = 5.92       # плашка вывода
SYMBOL = "Arial"      # ● ○ ▲ ▼ ► есть в Arial на любой машине, а в части фирменных шрифтов их нет
EXEC_MOTIFS = ("titlebar", "topline", "corner", "doublerule", "band", "ticker")


def fmt(v, digits=1):
    """Число по-русски: 1 240; 8,4; −3,1. Строку возвращает как есть."""
    if v is None: return "—"
    if isinstance(v, str): return v
    s = f"{abs(v):,.{digits}f}".replace(",", "\u00a0").replace(".", ",")
    return ("−" if v < 0 else "") + s


def signed(v, digits=1):
    return ("+" if v > 0 else "") + fmt(v, digits) if not isinstance(v, str) else v


def nice_step(x):
    e = 10 ** math.floor(math.log10(x)); f = x / e
    return (1 if f < 1.5 else 2 if f < 3 else 2.5 if f < 4 else 5 if f < 7.5 else 10) * e


def light(h):
    h = h.lstrip("#"); r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return 0.299 * r + 0.587 * g + 0.114 * b > 150


STATUS = {"g": "good", "green": "good", "з": "good", "a": "warn", "amber": "warn", "y": "warn", "ж": "warn",
          "r": "bad", "red": "bad", "к": "bad"}
STATUS_WORD = {"good": "В графике", "warn": "Есть риск", "bad": "Отставание"}
STEP = {"done": ("●", "good", "Готово"), "готово": ("●", "good", "Готово"), "wip": ("●", "warn", "В работе"),
        "в работе": ("●", "warn", "В работе"), "todo": ("○", "muted", "Не начато"), "не начато": ("○", "muted", "Не начато"),
        "risk": ("●", "bad", "Под угрозой"), "под угрозой": ("●", "bad", "Под угрозой")}


class ExecDeck(Deck):
    """Deck плюс слайды для руководителей, трекер разделов, источник, стикер и вывод на каждом слайде."""

    def __init__(self, style, company="Название компании", footer=True, label="", sections=None, confidential=""):
        super().__init__(style, company, footer, label)
        self.sections = list(sections or [])
        self.section_i = None
        self.confidential = confidential
        self.exhibit_n = 0
        self._tracker_left = W - M

    @property
    def acc(self):
        """Акцент, которым можно писать текст (жёлтым по белому нельзя)."""
        return self.S["accent"] if light(self.S["bg"]) != light(self.S["accent"]) or self.S["accent"] != "FFD60A" else self.S["ink"]

    def on(self, fill):
        """Цвет текста поверх заливки fill."""
        return "FFFFFF" if not light(fill) else ("111111" if light(self.S["bg"]) else self.S["bg"])

    # ---------- трекер, подвал, источник, вывод, стикер ----------
    def at(self, section):
        """Текущий раздел для трекера: номер с нуля или имя из sections. divider() переключает его сам."""
        self.section_i = self.sections.index(section) if isinstance(section, str) else section

    def decor(self, s, dark=False):
        super().decor(s, dark)
        S = self.S
        self._tracker_left = W - M
        if self.sections and self.section_i is not None:
            n, w, gap = len(self.sections), 1.05, 0.06
            x = W - M - n * w - (n - 1) * gap
            self._tracker_left = x
            g = s.shapes.add_group_shape(); g.name = "Трекер разделов"
            for i, name in enumerate(self.sections):
                cur = i == self.section_i
                self.box(g, x, 0.2, w, 0.05, fill=S["accent"] if cur else S["line"], radius=0)
                self.text(g, x, 0.29, w, 0.25, name, 8.5, S["ink"] if cur else S["muted"], bold=cur)
                x += w + gap
        if self.footer and self.confidential:
            self.text(s, W / 2 - 2.5, 6.98, 5.0, 0.3, self.confidential, 9.5, S["muted"], align="c", name="Гриф")

    def source(self, s, text):
        lead = "" if re.match(r"(?i)(источник|источники|примечани|данные)", text) else "Источник: "
        return self.text(s, M + self._shift(), SRC_Y, W - 2 * M - self._shift() - 1.0, 0.3, lead + text, 9.5, self.S["muted"], name="Источник")

    def so_what(self, s, text):
        S, x0 = self.S, M + self._shift()
        g = s.shapes.add_group_shape(); g.name = "Вывод"
        self.box(g, x0, SOWHAT_Y, W - M - x0, 0.5, fill=S["tint"], radius=0)
        self.box(g, x0, SOWHAT_Y, 0.07, 0.5, fill=S["accent"], radius=0)
        self.text(g, x0 + 0.25, SOWHAT_Y, W - M - x0 - 0.4, 0.5, text, 14, S["ink"], anchor="m")
        return g

    def sticker(self, s, text):
        S = self.S
        text = text.upper()
        w = 0.34 + 0.083 * len(text)
        right = self._tracker_left - 0.25 if self._tracker_left < W - M else W - M
        b = self.box(s, right - w, 0.16, w, 0.3, line=self.acc, radius=0, lw=1.0, name="Стикер")
        tf = b.text_frame; tf.text = text
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.runs[0]; r.font.size = Pt(9); r.font.bold = True; r.font.name = S["body"]; r.font.color.rgb = rgb(self.acc)
        return b

    def _frame(self, title, source=None, so_what=None, sticker=None, exhibit=None, size=28):
        """Слайд с заголовком-выводом. Возвращает (slide, x0, top, bottom): рабочее поле под содержимое."""
        s = self.slide(title, size=self.fit(title, W - 2 * M - self._shift(), 2, size))
        x0, top, bottom = M + self._shift(), TOP, BOTTOM
        if exhibit:
            self.exhibit_n += 1
            self.rich(s, x0, TOP - 0.06, W - M - x0, 0.3, [(f"Рис. {self.exhibit_n}. ", dict(bold=True, color=self.S["ink"])), (exhibit, {})],
                      11.5, self.S["muted"], name="Подпись рисунка")
            top = TOP + 0.34
        if source:
            self.source(s, source); bottom = SRC_Y - 0.12
        if so_what:
            self.so_what(s, so_what); bottom = SOWHAT_Y - 0.15
        if sticker:
            self.sticker(s, sticker)
        return s, x0, top, bottom

    def rich(self, s, x, y, w, h, runs, size=14, color=None, align="l", anchor="t", font=None, name=None, spacing=1.1):
        """Одна строка из кусков разного цвета и начертания: [("▲ ", {"color": …, "font": "Arial"}), ("+18 %", {"bold": True})]."""
        S = self.S
        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        if name: tb.name = name
        tf = tb.text_frame; tf.word_wrap = True
        for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"): setattr(tf, side, 0)
        tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
        p = tf.paragraphs[0]
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        p.line_spacing = spacing
        for t, o in runs:
            self._run(p, t, o, size, color, font)
        return tb

    def _run(self, p, t, o, size, color, font):
        S = self.S
        r = p.add_run(); r.text = t
        f = r.font
        f.size = Pt(o.get("size", size)); f.name = o.get("font", font or S["body"])
        f.bold = o.get("bold", False); f.italic = o.get("italic", False)
        f.color.rgb = rgb(o.get("color", color or S["ink"]))
        return r

    def _grid(self, s, x, y, w, header, rows, widths=None, align=None, size=13, rh=0.5, bold_rows=(), fills=None,
              rule_rows=(), header_size=11, name="Таблица"):
        """Родная таблица без стиля: волосяные линии между строками, жирная под шапкой.
        Ячейка: строка, число или список кусков [(текст, {color, bold, font, size})]. fills: {номер строки: HEX}."""
        S = self.S
        nr, nc = len(rows) + 1, len(header)
        gf = s.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(rh * nr))
        gf.name = name
        tbl = gf.table
        tblPr = tbl._tbl.tblPr
        for k in ("bandRow", "firstRow"): tblPr.set(k, "0")
        st = tblPr.find(qn("a:tableStyleId"))
        if st is not None: st.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"
        widths = widths or [2.2] + [1] * (nc - 1)
        for j, wv in enumerate(widths): tbl.columns[j].width = Inches(w * wv / sum(widths))
        align = align or ["l"] + ["c"] * (nc - 1)
        fills = fills or {}
        for i in range(nr):
            tbl.rows[i].height = Inches(rh)
            for j in range(nc):
                c = tbl.cell(i, j)
                val = header[j] if i == 0 else rows[i - 1][j]
                c.margin_left = c.margin_right = Inches(0.1); c.margin_top = c.margin_bottom = Inches(0.03)
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf = c.text_frame; tf.word_wrap = True
                p = tf.paragraphs[0]
                for r_ in list(p.runs): r_._r.getparent().remove(r_._r)
                p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align[j]]
                runs = val if isinstance(val, list) else [(fmt(val) if isinstance(val, float) else str(val), {})]
                base = dict(bold=i == 0 or i in bold_rows)
                for t, o in runs:
                    self._run(p, t, {**base, **o}, header_size if i == 0 else size, S["muted"] if i == 0 else S["ink"], None)
                tc = c._tc.get_or_add_tcPr()
                for k in list(tc):
                    if etree.QName(k).localname in ("lnL", "lnR", "lnT", "lnB", "noFill", "solidFill"): tc.remove(k)
                for edge in ("lnL", "lnR", "lnT", "lnB"):
                    top_rule = edge == "lnT" and i in rule_rows
                    visible = edge == "lnB" or top_rule
                    wpt = (1.25 if i == 0 or top_rule else 0.75) if visible else 0
                    ln = etree.SubElement(tc, qn(f"a:{edge}"), w=str(Pt(wpt)))
                    if visible:
                        sf = etree.SubElement(ln, qn("a:solidFill"))
                        etree.SubElement(sf, qn("a:srgbClr"), val=S["ink"] if (i == 0 or top_rule) else S["line"])
                    else:
                        etree.SubElement(ln, qn("a:noFill"))
                if i in fills:
                    sf = etree.SubElement(tc, qn("a:solidFill")); etree.SubElement(sf, qn("a:srgbClr"), val=fills[i])
                else:
                    etree.SubElement(tc, qn("a:noFill"))
        return gf

    # ---------- обложка, разделы, приложения ----------
    def cover(self, title, subtitle, meta, kicker=None, photo=False):
        """Строгая обложка без фото: вывод или тема, для кого, когда; гриф конфиденциальности справа внизу."""
        if photo: return super().cover(title, subtitle, meta, kicker, photo)
        S, m = self.S, self.S["motif"]
        s = self.slide(title=None, decor=False)
        motion.transition(s, "fade", dur=0.8)
        x0 = M + 0.1
        if m == "band": self.box(s, 0, 0, W, 0.55, fill=S["accent"], radius=0, name="Мотив: лента")
        elif m == "corner": self.box(s, 0, 0, 1.1, 1.1, fill=S["accent"], radius=0, name="Мотив: угол")
        elif m == "titlebar": self.box(s, x0 - 0.38, 2.02, 0.12, 1.7, fill=S["accent"], radius=0, name="Мотив: планка")
        elif m == "doublerule":
            for y in (1.38, 5.86): self.line(s, x0, y, W - M, y, S["ink"], 1.0); self.line(s, x0, y + 0.07, W - M, y + 0.07, S["ink"], 0.5)
        elif m in ("topline", "ticker"):
            self.line(s, x0, 5.9, W - M, 5.9, S["line"], 0.75); self.box(s, x0, 5.878, 1.4, 0.045, fill=S["accent"], radius=0)
        else:
            self.box(s, x0, 1.45, 1.0, 0.09, fill=S["accent"], radius=0, name="Мотив: черта")
        if m == "ticker" and self.label:
            self.text(s, x0, 0.75, 9, 0.35, self.label.upper(), 12, self.acc, font=S["mono"], bold=True)
        if kicker:
            self.text(s, x0, 1.6, 10.5, 0.4, kicker.upper(), 12, self.acc, bold=True)
        self.text(s, x0, 2.0, 10.9, 2.5, title, **self.head(self.fit(title, 10.9, 3, 46)), color=S["ink"], spacing=0.95, name="Заголовок")
        self.text(s, x0, 4.6, 10.0, 1.0, subtitle, 20, S["muted"], spacing=1.15)
        self.text(s, x0, 6.15, 7.5, 0.4, meta, 13, S["muted"])
        if self.confidential:
            self.text(s, W - M - 5.0, 6.15, 5.0, 0.4, self.confidential.upper(), 10.5, self.acc, bold=True, align="r", name="Гриф")
        return s

    def divider(self, number, title, note=""):
        """Раздел: номер и название слева, справа все разделы, текущий выделен. Без sections — как в pptx_kit."""
        if not self.sections: return super().divider(number, title, note)
        S = self.S
        self.section = title
        self.section_i = number - 1 if 0 < number <= len(self.sections) else self.section_i
        s = self.slide(title=None, decor=False)
        if S["motif"] == "band": self.box(s, 0, 0, W, 0.16, fill=S["accent"], radius=0)
        if S["motif"] == "corner": self.box(s, 0, 0, 0.36, 0.36, fill=S["accent"], radius=0)
        x0 = M + 0.1
        num = self.text(s, x0, 1.3, 5.5, 2.2, f"{number:02d}", **self.head(150), color=self.acc, spacing=0.85, name="!!Номер раздела")
        self.text(s, x0, 3.7, 6.2, 1.6, title, **self.head(self.fit(title, 6.2, 2, 40)), color=S["ink"], spacing=1.0)
        if note: self.text(s, x0, 5.25, 6.0, 0.9, note, 16, S["muted"], spacing=1.15)
        lx, n = 7.7, len(self.sections)
        h = min(0.72, 4.6 / n)
        y0 = (H - n * h) / 2
        items = []
        for i, name in enumerate(self.sections):
            y, cur = y0 + i * h, i == self.section_i
            if cur: self.box(s, lx - 0.25, y + 0.1, 0.07, h - 0.2, fill=S["accent"], radius=0)
            t = self.rich(s, lx, y, W - M - lx, h, [(f"{i + 1:02d}   ", dict(color=self.acc if cur else S["muted"], bold=True, font=S["mono"], size=14)),
                                                   (name, dict(color=S["ink"] if cur else S["muted"], bold=cur, size=18 if cur else 16))], anchor="m")
            self.line(s, lx, y + h, W - M, y + h, S["line"], 0.75)
            items.append(t)
        motion.Timeline(s).add(num, "fade_in", "after", dur=0.5).save()
        return s

    def appendix(self, items, title="Приложения", note=""):
        """Начало приложений: перечень запасных слайдов. items: [(код, название)], код вроде «П1»."""
        S = self.S
        self.section, self.section_i = title, (self.sections.index(title) if title in self.sections else None)
        s = self.slide(title=None, decor=False)
        x0 = M + 0.1
        self.text(s, x0, 1.2, 5.6, 1.4, title, **self.head(self.fit(title, 5.6, 1, 44)), color=S["ink"])
        self.text(s, x0, 2.4, 5.4, 1.4, note or "Расчёты, допущения и детали, к которым можно вернуться по вопросам.", 16, S["muted"], spacing=1.2)
        lx = 6.9
        h = min(0.6, 5.2 / max(1, len(items)))
        y0 = 1.25
        for i, (code, name) in enumerate(items):
            y = y0 + i * h
            self.rich(s, lx, y, W - M - lx, h, [(f"{code}   ", dict(color=self.acc, bold=True, font=S["mono"], size=13)), (name, dict(size=15))], anchor="m")
            self.line(s, lx, y + h, W - M, y + h, S["line"], 0.75)
        return s

    # ---------- резюме ----------
    def summary(self, title, points, lead=None, by_click=False, **kw):
        """Резюме для руководителя: 3–5 тезисов. points: [(вывод, опора одной-двумя строками)].
        by_click=True: тезисы по клику, прошлый бледнеет (так ведут разговор консультанты)."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        if lead:
            self.text(s, x0, top, W - M - x0, 0.7, lead, 17, S["ink"], spacing=1.15)
            top += 0.85
        n = len(points)
        h = (bot - top) / n
        items = []
        for i, (head, detail) in enumerate(points):
            y = top + i * h
            g = s.shapes.add_group_shape(); g.name = f"Тезис {i + 1}"
            self.line(g, x0, y, W - M, y, S["ink"] if i == 0 else S["line"], 1.25 if i == 0 else 0.75)
            self.text(g, x0, y + 0.14, 0.6, 0.5, f"{i + 1}", **self.head(22), color=self.acc)
            self.text(g, x0 + 0.7, y + 0.14, W - M - x0 - 0.7, h - 0.22,
                      [(head, dict(size=16.5, bold=True, color=S["ink"], after=3)), (detail, dict(size=13.5, color=S["muted"]))], spacing=1.12)
            items.append(g)
        if by_click: motion.dim_previous(s, items)
        else: motion.cascade(s, items, "fade_in", step=0.12, dur=0.4)
        return s

    def scqa(self, title, situation, complication, question, answer,
             labels=("Ситуация", "Осложнение", "Ключевой вопрос", "Ответ"), **kw):
        """Ситуация → осложнение → вопрос сверху, ответ на всю ширину снизу (по клику)."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        gap = 0.3
        w3 = (W - M - x0 - 2 * gap) / 3
        hq = (bot - top - gap) * 0.55
        cards = []
        for i, (lab, txt) in enumerate(zip(labels[:3], (situation, complication, question))):
            x = x0 + i * (w3 + gap)
            g = s.shapes.add_group_shape(); g.name = lab
            self.box(g, x, top, w3, hq, fill=S["card"], line=None if S["card"] != S["bg"] else S["line"])
            self.text(g, x + 0.3, top + 0.25, w3 - 0.6, 0.35, f"{i + 1}  {lab.upper()}", 11, self.acc, bold=True)
            self.text(g, x + 0.3, top + 0.7, w3 - 0.6, hq - 0.9, txt, 15, S["ink"], spacing=1.18)
            cards.append(g)
        ya = top + hq + gap
        g = s.shapes.add_group_shape(); g.name = labels[3]
        self.box(g, x0, ya, W - M - x0, bot - ya, fill=S["accent"])
        self.text(g, x0 + 0.35, ya + 0.25, 4, 0.35, labels[3].upper(), 11, S["accent_ink"], bold=True)
        self.text(g, x0 + 0.35, ya + 0.65, W - M - x0 - 0.7, bot - ya - 0.8, answer, **self.head(self.fit(answer, W - M - x0 - 0.7, 2, 22)),
                  color=S["accent_ink"], spacing=1.1)
        t = motion.cascade(s, cards, "fade_in", step=0.15, dur=0.4, timeline=motion.Timeline(s))
        t.add(g, "wipe_in", "click", dur=0.5, variant="from-left")
        t.save()
        return s

    def kpis(self, title, items, cols=None, **kw):
        """Плитки показателей. items: [(показатель, значение, изменение, хорошо)]: «Выручка», «4,2 млрд сум», «+18 % г/г», True.
        Стрелка по знаку изменения, цвет по «хорошо»: True зелёный, False красный, None серый."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        n = len(items)
        cols = cols or (n if n <= 4 else -(-n // 2))
        rows = -(-n // cols)
        gap = 0.3
        w = (W - M - x0 - gap * (cols - 1)) / cols
        h = min(2.6, (bot - top - gap * (rows - 1)) / rows)
        tiles = []
        for i, it in enumerate(items):
            lab, val = it[0], it[1]
            delta = it[2] if len(it) > 2 else ""
            good = it[3] if len(it) > 3 else None
            x, y = x0 + (i % cols) * (w + gap), top + (i // cols) * (h + gap)
            g = s.shapes.add_group_shape(); g.name = f"Показатель {i + 1}"
            self.box(g, x, y, w, h, fill=S["card"], line=None if S["card"] != S["bg"] else S["line"])
            self.text(g, x + 0.3, y + 0.25, w - 0.6, 0.6, lab, 13, S["muted"], spacing=1.1)
            self.text(g, x + 0.3, y + 0.75, w - 0.6, h - 1.35, val, **self.head(self.fit(val, w - 0.6, 1, 40 if rows == 1 else 32)),
                      color=S["ink"], anchor="m", spacing=0.95)
            if delta:
                col = S["muted"] if good is None else S["good"] if good else S["bad"]
                arrow = "▼" if str(delta).strip()[:1] in "−-–" else "▲"
                self.rich(g, x + 0.3, y + h - 0.55, w - 0.6, 0.35, [(arrow + " ", dict(color=col, font=SYMBOL, size=11)),
                                                                   (str(delta), dict(color=col, bold=True))], 13)
            tiles.append(g)
        motion.cascade(s, tiles, "zoom_in", step=0.1, dur=0.45)
        return s

    # ---------- цифры: мост, футбольное поле, сопоставимые компании ----------
    def waterfall(self, title, steps, unit="", digits=1, takeaway=None, **kw):
        """Мост «было → стало». steps: [(подпись, значение, "total")] для итогов и [(подпись, ±изменение)] для шагов.
        Итог можно дать как None: посчитается. Рост зелёный, снижение красное, последний итог в акценте.
        Нарисован фигурами: подписи всегда над столбиками, между столбиками пунктир уровня."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        bars, run = [], 0.0
        for st in steps:
            lab, v = st[0], st[1]
            kind = st[2] if len(st) > 2 else "delta"
            if kind == "total":
                v = run if v is None else v
                bars.append((lab, min(0, v), max(0, v), "total", v, v)); run = v
            else:
                bars.append((lab, min(run, run + v), max(run, run + v), "up" if v >= 0 else "down", v, run + v)); run += v
        vmin, vmax = min(0, min(b[1] for b in bars)), max(b[2] for b in bars)
        cw = 8.4 if takeaway else W - M - x0
        if unit: self.text(s, x0, top, cw, 0.3, unit, 11.5, S["muted"])
        y_top, y_bot = top + (0.35 if unit else 0) + 0.38, bot - 0.62
        k = (y_bot - y_top) / ((vmax - vmin) or 1)
        yv = lambda v: y_bot - (v - vmin) * k
        n = len(bars)
        slot = cw / n
        bw = slot * 0.58
        self.line(s, x0, yv(0), x0 + cw, yv(0), S["ink"], 1.0, name="Ось")
        groups, neg = [], []
        for i, (lab, lo, hi, kind, v, end) in enumerate(bars):
            x = x0 + i * slot + (slot - bw) / 2
            col = (self.S["accent"] if i == n - 1 else S["ink"]) if kind == "total" else S["good"] if kind == "up" else S["bad"]
            g = s.shapes.add_group_shape(); g.name = f"Столбик {i + 1}"
            self.box(g, x, yv(hi), bw, max(0.02, (hi - lo) * k), fill=col, radius=0)
            txt = fmt(v, digits) if kind == "total" else signed(v, digits)
            below = kind == "down" and yv(lo) + 0.36 <= y_bot
            ly = yv(lo) + 0.05 if below else yv(hi) - 0.33
            self.text(g, x - 0.35, ly, bw + 0.7, 0.28, txt, 13, S["bad"] if kind == "down" else S["ink"], bold=kind == "total", align="c")
            if i < n - 1:
                self.line(g, x + bw, yv(end), x + slot, yv(end), S["muted"], 0.75, dash=True)
            self.text(s, x0 + i * slot + 0.03, y_bot + 0.1, slot - 0.06, 0.5, lab, 11.5, S["muted"], align="c", spacing=1.0)
            groups.append(g)
            if kind == "down": neg.append(i)
        if takeaway: self._takeaway(s, x0 + cw + 0.5, top, bot, takeaway)
        motion.waterfall(s, groups, negative=neg)
        return s

    def _takeaway(self, s, tx, top, bot, takeaway):
        S = self.S
        big, small = takeaway
        self.line(s, tx, top + 0.3, tx, bot - 0.3, S["line"], 1)
        self.text(s, tx + 0.35, top + 0.5, W - M - tx - 0.35, 1.5, big, **self.head(self.fit(big, W - M - tx - 0.35, 1, 50)),
                  color=self.acc, anchor="b", spacing=0.9)
        self.text(s, tx + 0.35, top + 2.15, W - M - tx - 0.35, 2.6, small, 15, S["muted"], spacing=1.2)

    def football(self, title, rows, marker=None, unit="", digits=0, takeaway=None, **kw):
        """Футбольное поле: диапазоны оценки по методам. rows: [(метод, от, до, пояснение)].
        marker: (значение, подпись) — вертикальный пунктир цены предложения или текущей цены."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        lw = 3.0
        right = W - M - 3.5 if takeaway else W - M
        xa, xb = x0 + lw + 0.55, right - 0.55
        lo = min(r[1] for r in rows); hi = max(r[2] for r in rows)
        if marker: lo, hi = min(lo, marker[0]), max(hi, marker[0])
        step = nice_step((hi - lo) / 5)
        vmin = math.floor((lo - (hi - lo) * 0.04) / step) * step
        vmax = math.ceil((hi + (hi - lo) * 0.04) / step) * step
        xv = lambda v: xa + (v - vmin) / (vmax - vmin) * (xb - xa)
        y0, y1 = top + (0.5 if marker else 0.1), bot - 0.6
        n = len(rows)
        rh = (y1 - y0) / n
        bh = min(0.42, rh * 0.48)
        v = vmin
        while v <= vmax + 1e-9:
            self.line(s, xv(v), y0, xv(v), y1, S["line"], 0.5)
            self.text(s, xv(v) - 0.6, y1 + 0.08, 1.2, 0.28, fmt(v, digits), 11, S["muted"], align="c")
            v += step
        if unit: self.text(s, xb - 2.5, y1 + 0.34, 2.5 + 0.55, 0.28, unit, 11, S["muted"], align="r")
        bars = []
        for i, r in enumerate(rows):
            name, a, b = r[0], r[1], r[2]
            note = r[3] if len(r) > 3 else ""
            yc = y0 + i * rh + rh / 2
            if i: self.line(s, x0, y0 + i * rh, W - M if not takeaway else right, y0 + i * rh, S["line"], 0.5)
            self.text(s, x0, yc - 0.34, lw, 0.68, [(name, dict(bold=True, size=14, color=S["ink"])), (note, dict(size=11.5, color=S["muted"]))] if note else name,
                      14, S["ink"], anchor="m", spacing=1.05)
            g = s.shapes.add_group_shape(); g.name = f"Диапазон {i + 1}"
            self.box(g, xv(a), yc - bh / 2, max(0.04, xv(b) - xv(a)), bh, fill=mix(S["accent"], S["bg"], 0.12 if i % 2 == 0 else 0.4), radius=0)
            self.text(g, xv(a) - 1.05, yc - 0.15, 1.0, 0.3, fmt(a, digits), 12, S["ink"], align="r")
            self.text(g, xv(b) + 0.05, yc - 0.15, 1.0, 0.3, fmt(b, digits), 12, S["ink"])
            bars.append(g)
        t = motion.Timeline(s)
        for i, g in enumerate(bars):
            t.add(g, "wipe_in", "after" if i == 0 else "with", delay=i * 0.12, dur=0.45, variant="from-left")
        if marker:
            mv, ml = marker
            ln = self.line(s, xv(mv), y0 - 0.12, xv(mv), y1, S["ink"], 1.5, dash=True, name="Метка")
            lab = self.text(s, xv(mv) - 1.6, y0 - 0.47, 3.2, 0.3, ml, 12, S["ink"], bold=True, align="c", name="Метка: подпись")
            t.add(ln, "wipe_in", "click", dur=0.5, variant="from-top")
            t.add(lab, "fade_in", "with", delay=0.3, dur=0.3)
        t.save()
        if takeaway: self._takeaway(s, right + 0.3, top, bot, takeaway)
        return s

    def comps(self, title, header, rows, target=None, stats=("Медиана", "Среднее"), digits=1, widths=None, **kw):
        """Сопоставимые компании или сделки. Числовые столбцы выровнены вправо; медиана и среднее считаются сами.
        target: номер строки (с нуля) или имя компании, которую выделить; выделение проявится по клику."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        nc = len(header)
        num = [j for j in range(1, nc) if all(isinstance(r[j], (int, float)) for r in rows)]
        out = [[fmt(v, digits) if j in num else v for j, v in enumerate(r)] for r in rows]
        for st in stats:
            row = [st]
            for j in range(1, nc):
                vals = sorted(r[j] for r in rows) if j in num else None
                if not vals: row.append("—"); continue
                mid = len(vals) // 2
                v = (vals[mid] if len(vals) % 2 else (vals[mid - 1] + vals[mid]) / 2) if st.lower().startswith("мед") else sum(vals) / len(vals)
                row.append(fmt(v, digits))
            out.append(row)
        nr = len(out) + 1
        rh = min(0.5, (bot - top) / nr)
        tw = W - M - x0
        ti = target if isinstance(target, int) else next((i for i, r in enumerate(rows) if r[0] == target), None)
        hl = None
        if ti is not None:
            hl = self.box(s, x0, top + rh * (ti + 1), tw, rh, fill=S["tint"], radius=0, name="Выделение строки")
        first_stat = len(rows) + 1
        gf = self._grid(s, x0, top, tw, header, out, widths=widths or [2.6] + [1] * (nc - 1), align=["l"] + ["r"] * (nc - 1), size=13, rh=rh,
                        bold_rows=tuple(range(first_stat, nr)) + ((ti + 1,) if ti is not None else ()), rule_rows=(first_stat,))
        t = motion.Timeline(s); t.add(gf, "fade_in", "after", dur=0.4)
        if hl is not None: t.add(hl, "wipe_in", "click", dur=0.45, variant="from-left")
        t.save()
        return s

    # ---------- качественные сравнения ----------
    def _harvey(self, s, cx, cy, d, score, color):
        S = self.S
        o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2), Inches(d), Inches(d))
        o.line.color.rgb = rgb(color); o.line.width = Pt(1.25); o.shadow.inherit = False
        if score >= 4:
            o.fill.solid(); o.fill.fore_color.rgb = rgb(color)
        else:
            o.fill.solid(); o.fill.fore_color.rgb = rgb(S["bg"])
            if score > 0:
                p = s.shapes.add_shape(MSO_SHAPE.PIE, Inches(cx - d / 2), Inches(cy - d / 2), Inches(d), Inches(d))
                p.adjustments[0] = 270 * 0.6
                p.adjustments[1] = ((270 + 90 * score) % 360) * 0.6
                p.fill.solid(); p.fill.fore_color.rgb = rgb(color); p.line.fill.background(); p.shadow.inherit = False
        return o

    def harvey(self, title, criteria, options, scores, recommended=None,
               legend=("нет", "слабо", "частично", "в основном", "полностью"), **kw):
        """Шары Харви: варианты по критериям. scores[критерий][вариант] от 0 до 4 (четверти круга).
        recommended: номер варианта; его столбец подсветится по клику."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        lw = 3.7
        no, nc = len(options), len(criteria)
        cw = (W - M - x0 - lw) / no
        hh = 0.75
        lg = 0.45 if legend else 0
        rh = min(0.72, (bot - top - hh - lg) / nc)
        band = None
        if recommended is not None:
            band = self.box(s, x0 + lw + recommended * cw + 0.06, top, cw - 0.12, hh + nc * rh, fill=S["tint"], radius=0, name="Рекомендуемый вариант")
        for j, o in enumerate(options):
            xc = x0 + lw + j * cw
            if j == recommended:
                self.text(s, xc, top + 0.06, cw, 0.25, "РЕКОМЕНДУЕМ", 9, self.acc, bold=True, align="c")
            self.text(s, xc + 0.1, top + 0.3, cw - 0.2, hh - 0.3, o, **self.head(15), color=self.acc if j == recommended else S["ink"], align="c", spacing=1.0)
        self.line(s, x0, top + hh, W - M, top + hh, S["ink"], 1.25)
        cols = [s.shapes.add_group_shape() for _ in options]
        for j, g in enumerate(cols): g.name = f"Оценки: {options[j]}"
        d = min(0.4, rh * 0.58)
        for i, c in enumerate(criteria):
            y = top + hh + i * rh
            self.text(s, x0, y, lw - 0.2, rh, c, 14, S["ink"], anchor="m", spacing=1.05)
            self.line(s, x0, y + rh, W - M, y + rh, S["line"], 0.75)
            for j in range(no):
                self._harvey(cols[j], x0 + lw + j * cw + cw / 2, y + rh / 2, d, scores[i][j], S["ink"])
        if legend:
            x, y = x0, bot - 0.3
            for k, lab in enumerate(legend):
                self._harvey(s, x + 0.13, y + 0.13, 0.24, k, S["muted"])
                self.text(s, x + 0.35, y, 1.6, 0.28, lab, 11, S["muted"], anchor="m")
                x += 0.45 + 0.09 * len(lab) + 0.25
        t = motion.Timeline(s)
        for j, g in enumerate(cols): t.add(g, "fade_in", "after" if j == 0 else "with", delay=j * 0.12, dur=0.4)
        if band is not None: t.add(band, "wipe_in", "click", dur=0.5, variant="from-top")
        t.save()
        return s

    def options(self, title, options, recommended=None, **kw):
        """2–4 варианта карточками. options: [(название, суть, [плюсы], [минусы], итог одной строкой)].
        Рекомендуемый в рамке акцента; по клику остальные бледнеют."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        n = len(options)
        gap = 0.3
        w = (W - M - x0 - gap * (n - 1)) / n
        cards = []
        for i, (name, gist, pros, cons, bottom) in enumerate(options):
            x = x0 + i * (w + gap)
            rec = i == recommended
            g = s.shapes.add_group_shape(); g.name = f"Вариант {i + 1}"
            self.box(g, x, top, w, bot - top, fill=S["card"], line=S["accent"] if rec else (None if S["card"] != S["bg"] else S["line"]), lw=2.25 if rec else 0.75)
            if rec:
                tag = self.box(g, x + w - 1.75, top, 1.75, 0.32, fill=S["accent"], radius=0)
                tag.text_frame.text = "РЕКОМЕНДУЕМ"
                p = tag.text_frame.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
                r = p.runs[0]; r.font.size = Pt(9.5); r.font.bold = True; r.font.name = S["body"]; r.font.color.rgb = rgb(S["accent_ink"])
            self.text(g, x + 0.3, top + 0.42, w - 0.6, 0.45, f"ВАРИАНТ {chr(0x410 + i) if i < 5 else i + 1}", 10.5, S["muted"], bold=True)
            self.text(g, x + 0.3, top + 0.75, w - 0.6, 0.85, name, **self.head(self.fit(name, w - 0.6, 2, 20)), color=S["ink"], spacing=1.0)
            self.text(g, x + 0.3, top + 1.6, w - 0.6, 0.9, gist, 13, S["muted"], spacing=1.15)
            y = top + 2.55
            for sign, items, col in (("+", pros, S["good"]), ("−", cons, S["bad"])):
                for it in items:
                    self.rich(g, x + 0.3, y, w - 0.6, 0.5, [(sign + "  ", dict(color=col, bold=True, size=14)), (it, {})], 13, spacing=1.1)
                    y += 0.36 + 0.18 * (len(it) * 0.085 > (w - 0.9))
            self.line(g, x + 0.3, bot - 0.72, x + w - 0.3, bot - 0.72, S["line"], 0.75)
            self.text(g, x + 0.3, bot - 0.62, w - 0.6, 0.5, bottom, 13.5, S["ink"], bold=True, anchor="m", spacing=1.05)
            cards.append(g)
        t = motion.cascade(s, cards, "float_in", step=0.12, dur=0.45, timeline=motion.Timeline(s))
        if recommended is not None:
            others = [c for i, c in enumerate(cards) if i != recommended]
            for k, c in enumerate(others): t.add(c, "transparency", "click" if k == 0 else "with", dur=0.4)
        t.save()
        return s

    def nine_box(self, title, cells, axes=("Результат", "Потенциал"), labels=None, **kw):
        """Матрица 9 клеток: результат по горизонтали, потенциал по вертикали. cells: 3 строки по 3 списка имён,
        сверху вниз (высокий потенциал первым), слева направо (низкий результат первым)."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        labels = labels or [["Скрытый потенциал", "Растущая звезда", "Звезда"],
                            ["Под вопросом", "Надёжное ядро", "Сильный исполнитель"],
                            ["Зона риска", "Стабильный исполнитель", "Эксперт"]]
        gx, gap = x0 + 1.0, 0.12
        gw, gh = W - M - gx, bot - top - 0.62
        cw, ch = (gw - 2 * gap) / 3, (gh - 2 * gap) / 3
        tiles = []
        for r in range(3):
            for c in range(3):
                score = (2 - r) + c
                x, y = gx + c * (cw + gap), top + r * (ch + gap)
                fill = S["accent"] if score == 4 else mix(S["accent"], S["bg"], 0.9 - 0.16 * score)
                ink = self.on(fill) if score == 4 else S["ink"]
                names = cells[r][c]
                g = s.shapes.add_group_shape(); g.name = labels[r][c]
                self.box(g, x, y, cw, ch, fill=fill, radius=0)
                self.text(g, x + 0.2, y + 0.14, cw - 0.9, 0.35, labels[r][c], **self.head(13.5), color=ink)
                self.text(g, x + cw - 0.65, y + 0.12, 0.45, 0.35, str(len(names)), 13, ink, bold=True, align="r")
                self.text(g, x + 0.2, y + 0.52, cw - 0.4, ch - 0.6, " · ".join(names), 11.5, ink if score == 4 else S["muted"], spacing=1.15)
                tiles.append(g)
        for i, lev in enumerate(("Высокий", "Средний", "Низкий")):
            self.text(s, x0, top + i * (ch + gap), 0.9, ch, lev, 11, S["muted"], anchor="m")
            self.text(s, gx + i * (cw + gap), top + gh + 0.08, cw, 0.28, ("Низкий", "Средний", "Высокий")[i], 11, S["muted"], align="c")
        self.text(s, gx, top + gh + 0.34, gw, 0.28, axes[0] + " →", 12, S["ink"], bold=True, align="c")
        lab = self.text(s, x0 - 1.55, top + gh / 2 - 0.15, 3.2, 0.3, axes[1] + " →", 12, S["ink"], bold=True, align="c")
        lab.rotation = 270
        motion.stagger_grid(s, tiles, cols=3, effect="fade_in", step=0.1, dur=0.4)
        return s

    # ---------- статус проекта ----------
    def rag(self, title, rows, header=("Направление", "Статус", "Тренд", "Комментарий", "Ответственный"), overall=None, widths=None, **kw):
        """Статус по направлениям светофором. rows: [(направление, "G"|"A"|"R", "up"|"flat"|"down", комментарий, ответственный)].
        overall: общий статус строкой над таблицей ("A" или ("A", "пояснение")). Красные строки подсвечиваются по клику."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        tw = W - M - x0
        if overall:
            st, why = (overall, "") if isinstance(overall, str) else overall
            key = STATUS[st.lower()]
            self.rich(s, x0, top, tw, 0.4, [("Общий статус:  ", dict(color=S["muted"])), ("● ", dict(color=S[key], font=SYMBOL)),
                                            (STATUS_WORD[key], dict(bold=True)), (("   " + why) if why else "", dict(color=S["muted"]))], 15)
            top += 0.55
        out, red = [], []
        for i, r in enumerate(rows):
            key = STATUS[str(r[1]).lower()]
            tr = {"up": ("▲", "good"), "flat": ("►", "muted"), "down": ("▼", "bad")}[r[2]]
            out.append([r[0], [("● ", dict(color=S[key], font=SYMBOL, size=14)), (STATUS_WORD[key], {})],
                        [(tr[0], dict(color=S[tr[1]], font=SYMBOL, size=12))], r[3], r[4]])
            if key == "bad": red.append(i)
        rh = min(0.62, (bot - top) / (len(out) + 1))
        hls = [self.box(s, x0, top + rh * (i + 1), tw, rh, fill=mix(S["bad"], S["bg"], 0.88), radius=0, name="Красная строка") for i in red]
        gf = self._grid(s, x0, top, tw, list(header), out, widths=widths or [2.4, 1.7, 0.8, 5.0, 2.0], align=["l", "l", "c", "l", "l"], size=12.5, rh=rh)
        t = motion.Timeline(s); t.add(gf, "fade_in", "after", dur=0.4)
        for k, h_ in enumerate(hls): t.add(h_, "wipe_in", "click" if k == 0 else "with", dur=0.45, variant="from-left")
        t.save()
        return s

    def next_steps(self, title, rows, header=("Шаг", "Ответственный", "Срок", "Статус"), widths=None, **kw):
        """Следующие шаги. rows: [(шаг, ответственный, срок, статус)], статус: done | wip | todo | risk (или по-русски)."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        out = []
        for i, r in enumerate(rows):
            st = STEP.get(str(r[3]).lower(), ("●", "muted", str(r[3])))
            col = S["muted"] if st[1] == "muted" else S[st[1]]
            out.append([str(i + 1), r[0], r[1], r[2], [(st[0] + " ", dict(color=col, font=SYMBOL, size=13)), (st[2], {})]])
        rh = min(0.6, (bot - top) / (len(out) + 1))
        gf = self._grid(s, x0, top, W - M - x0, ["№"] + list(header), out, widths=widths or [0.5, 5.6, 2.3, 1.7, 1.8],
                        align=["l", "l", "l", "l", "l"], size=13, rh=rh)
        motion.Timeline(s).add(gf, "fade_in", "after", dur=0.4).save()
        return s

    def roadmap(self, title, periods, lanes, today=None, **kw):
        """Дорожная карта. periods: подписи столбцов («I кв. 2027»…). lanes: [(дорожка, [(начало, конец, подпись[, ключевое])])],
        начало и конец в долях периодов с нуля: (0, 2, "Пилот") занимает два первых периода. Конец None — веха-ромб.
        today: положение линии «Сегодня» в тех же единицах."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        lw = 2.4
        xa, xb = x0 + lw, W - M
        np_ = len(periods)
        pw = (xb - xa) / np_
        xp = lambda p: xa + p * pw
        hh = 0.45
        lh = min(1.0, (bot - top - hh) / len(lanes))
        for j, p in enumerate(periods):
            self.text(s, xp(j), top, pw, hh - 0.1, p, 11.5, S["muted"], bold=True, align="c", font=S["mono"])
            self.line(s, xp(j), top + hh, xp(j), top + hh + lh * len(lanes), S["line"], 0.5)
        self.line(s, xb, top + hh, xb, top + hh + lh * len(lanes), S["line"], 0.5)
        self.line(s, x0, top + hh, xb, top + hh, S["ink"], 1.25)
        groups, miles = [], []
        for i, (lane, items) in enumerate(lanes):
            y = top + hh + i * lh
            self.text(s, x0, y, lw - 0.2, lh, lane, 13.5, S["ink"], bold=True, anchor="m", spacing=1.05)
            self.line(s, x0, y + lh, xb, y + lh, S["line"], 0.75)
            g = s.shapes.add_group_shape(); g.name = f"Дорожка {i + 1}"
            bh = min(0.44, lh * 0.52)
            for it in items:
                a, b, lab = it[0], it[1], it[2]
                key = it[3] if len(it) > 3 else False
                if b is None or b == a:
                    d = 0.3
                    m = s.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(xp(a) - d / 2), Inches(y + lh / 2 - d / 2), Inches(d), Inches(d))
                    m.fill.solid(); m.fill.fore_color.rgb = rgb(S["accent"] if key else S["ink"]); m.line.fill.background(); m.shadow.inherit = False
                    m.name = f"Веха: {lab}"
                    self.text(s, xp(a) + 0.2, y + lh / 2 - 0.15, 2.6, 0.3, lab, 11.5, S["ink"], bold=key)
                    miles.append(m)
                    continue
                fill = S["accent"] if key else mix(S["muted"], S["bg"], 0.35)
                bx = self.box(g, xp(a) + 0.04, y + lh / 2 - bh / 2, (b - a) * pw - 0.08, bh, fill=fill, radius=0.05 if S["radius"] else 0)
                fits = len(lab) * 0.085 < (b - a) * pw - 0.3
                if fits:
                    tf = bx.text_frame; tf.text = lab; tf.margin_left = Inches(0.12); tf.word_wrap = False
                    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                    r = tf.paragraphs[0].runs[0]; r.font.size = Pt(11.5); r.font.name = S["body"]; r.font.bold = key
                    r.font.color.rgb = rgb(self.on(fill))
                else:
                    self.text(g, xp(b) + 0.06, y + lh / 2 - 0.15, 2.4, 0.3, lab, 11.5, S["ink"])
            groups.append(g)
        t = motion.Timeline(s)
        for i, g in enumerate(groups): t.add(g, "wipe_in", "after" if i == 0 else "with", delay=i * 0.15, dur=0.6, variant="from-left")
        for m in miles: t.add(m, "zoom_in", "after", dur=0.25)
        if today is not None:
            ln = self.line(s, xp(today), top + hh - 0.05, xp(today), top + hh + lh * len(lanes), S["accent"], 1.5, dash=True, name="Сегодня")
            lab = self.text(s, xp(today) - 0.6, top + hh + lh * len(lanes) + 0.05, 1.2, 0.28, "Сегодня", 11, self.acc, bold=True, align="c")
            t.add(ln, "wipe_in", "after", dur=0.4, variant="from-top"); t.add(lab, "fade_in", "with", dur=0.3)
        t.save()
        return s

    # ---------- структура мысли ----------
    def _elbow(self, s, x1, y1, x2, ys, color, width=1.0):
        """Скобка: от (x1, y1) вправо до середины, вертикаль через все ys, ответвления до x2."""
        xm = (x1 + x2) / 2
        self.line(s, x1, y1, xm, y1, color, width)
        if len(ys) > 1: self.line(s, xm, min(ys + [y1]), xm, max(ys + [y1]), color, width)
        for y in ys: self.line(s, xm, y, x2, y, color, width)
        return xm

    def issue_tree(self, title, root, branches, by_click=False, **kw):
        """Дерево проблем или гипотез. branches: [(ветка, [листья])]; лист — строка или (строка, "yes"|"no"|"open"):
        гипотеза подтверждена, опровергнута, не проверена."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        cw0, cw1, gap = 2.7, 3.2, 0.6
        x1 = x0 + cw0 + gap
        x2 = x1 + cw1 + gap
        cw2 = W - M - x2
        L = sum(max(1, len(lv)) for _, lv in branches)
        slot = (bot - top) / L
        y = top
        centers, leaf_rows = [], []
        for b, leaves in branches:
            k = max(1, len(leaves))
            centers.append(y + k * slot / 2)
            leaf_rows.append([y + (j + 0.5) * slot for j in range(len(leaves))])
            y += k * slot
        yc = (top + bot) / 2
        rh = min(1.6, bot - top)
        rg = s.shapes.add_group_shape(); rg.name = "Корень"
        self.box(rg, x0, yc - rh / 2, cw0, rh, fill=S["accent"])
        self.text(rg, x0 + 0.2, yc - rh / 2 + 0.1, cw0 - 0.4, rh - 0.2, root, **self.head(16), color=S["accent_ink"], anchor="m", spacing=1.05)
        t = motion.Timeline(s); t.add(rg, "fade_in", "after", dur=0.4)
        lines = s.shapes.add_group_shape(); lines.name = "Связи"
        self._elbow(lines, x0 + cw0, yc, x1, centers, S["muted"])
        t.add(lines, "wipe_in", "after", dur=0.4, variant="from-left")
        bh = min(1.0, slot * 0.82)
        lh = min(0.75, slot * 0.8)
        marks = {"yes": ("●", S["good"]), "no": ("●", S["bad"]), "open": ("○", S["muted"])}
        for i, ((b, leaves), cy) in enumerate(zip(branches, centers)):
            g = s.shapes.add_group_shape(); g.name = f"Ветка {i + 1}"
            self.box(g, x1, cy - bh / 2, cw1, bh, fill=S["card"], line=None if S["card"] != S["bg"] else S["line"])
            self.text(g, x1 + 0.2, cy - bh / 2 + 0.06, cw1 - 0.4, bh - 0.12, b, 14, S["ink"], bold=True, anchor="m", spacing=1.05)
            if leaves:
                self._elbow(g, x1 + cw1, cy, x2, leaf_rows[i], S["line"], 0.75)
            for lf, ly in zip(leaves, leaf_rows[i]):
                text, mk = (lf, None) if isinstance(lf, str) else lf
                self.box(g, x2, ly - lh / 2, cw2, lh, line=S["line"], fill=S["bg"])
                if mk:
                    ch, col = marks[mk]
                    self.rich(g, x2 + 0.15, ly - lh / 2, cw2 - 0.3, lh, [(ch + "  ", dict(color=col, font=SYMBOL, size=12)), (text, {})], 12.5, anchor="m", spacing=1.05)
                else:
                    self.text(g, x2 + 0.15, ly - lh / 2, cw2 - 0.3, lh, text, 12.5, S["ink"], anchor="m", spacing=1.05)
            t.add(g, "fade_in", "click" if by_click else ("after" if i == 0 else "with"), delay=0 if by_click else i * 0.15, dur=0.4)
        t.save()
        return s

    def driver_tree(self, title, root, **kw):
        """Дерево драйверов показателя. Узел: (показатель, значение, изменение, [дети], операция) или dict с ключами
        label, value, delta, children, op («×», «+», «−»), good (True/False/None для цвета изменения), hot (выделить)."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)

        def norm(n):
            if isinstance(n, dict): return dict(dict(children=[], op="", delta="", good=None, hot=False), **n)
            keys = ("label", "value", "delta", "children", "op")
            d = dict(children=[], op="", delta="", good=None, hot=False); d.update(zip(keys, n)); return d
        tree = norm(root)

        def build(n):
            n["children"] = [build(norm(c)) for c in n["children"]]
            n["leaves"] = sum(c["leaves"] for c in n["children"]) or 1
            n["depth"] = 1 + max([c["depth"] for c in n["children"]] or [0])
            return n
        build(tree)
        D = tree["depth"]
        gap = 0.75
        cw = min(2.7, (W - M - x0 - gap * (D - 1)) / D)
        slot = (bot - top) / tree["leaves"]
        nh = min(1.05, slot * 0.86)
        levels = [[] for _ in range(D)]

        def place(n, y, level):
            n["y"] = y + n["leaves"] * slot / 2
            n["x"] = x0 + level * (cw + gap)
            yy = y
            for c in n["children"]:
                place(c, yy, level + 1); yy += c["leaves"] * slot
            levels[level].append(n)
        place(tree, top, 0)
        t = motion.Timeline(s)
        for lv, nodes in enumerate(levels):
            g = s.shapes.add_group_shape(); g.name = f"Уровень {lv + 1}"
            for n in nodes:
                x, y = n["x"], n["y"]
                hot = n["hot"] or lv == 0
                self.box(g, x, y - nh / 2, cw, nh, fill=S["accent"] if lv == 0 else S["card"],
                         line=S["accent"] if (hot and lv) else (None if S["card"] != S["bg"] else S["line"]), lw=2 if hot and lv else 0.75)
                ink = S["accent_ink"] if lv == 0 else S["ink"]
                mut = S["accent_ink"] if lv == 0 else S["muted"]
                self.text(g, x + 0.15, y - nh / 2 + 0.08, cw - 0.3, 0.3, n["label"], 11.5, mut)
                self.text(g, x + 0.15, y - nh / 2 + 0.34, cw - 0.3, 0.42, n["value"], **self.head(self.fit(str(n["value"]), cw - 0.3, 1, 19)), color=ink)
                if n["delta"]:
                    neg = str(n["delta"]).strip()[:1] in "−-–"
                    good = (not neg) if n["good"] is None else n["good"]
                    col = S["accent_ink"] if lv == 0 else (S["good"] if good else S["bad"])
                    self.text(g, x + 0.15, y + nh / 2 - 0.32, cw - 0.3, 0.26, str(n["delta"]), 11, col, bold=True)
                if n["children"]:
                    xm = self._elbow(g, x + cw, y, n["children"][0]["x"], [c["y"] for c in n["children"]], S["muted"], 0.9)
                    if n["op"] and len(n["children"]) > 1:
                        cy = (n["children"][0]["y"] + n["children"][1]["y"]) / 2
                        o = g.shapes.add_shape(MSO_SHAPE.OVAL, Inches(xm - 0.17), Inches(cy - 0.17), Inches(0.34), Inches(0.34))
                        o.fill.solid(); o.fill.fore_color.rgb = rgb(S["bg"]); o.line.color.rgb = rgb(S["muted"]); o.line.width = Pt(0.9)
                        o.shadow.inherit = False
                        tf = o.text_frame; tf.text = n["op"]
                        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
                        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
                        r = p.runs[0]; r.font.size = Pt(13); r.font.bold = True; r.font.name = S["body"]; r.font.color.rgb = rgb(S["ink"])
            t.add(g, "fade_in" if lv == 0 else "wipe_in", "after", dur=0.45, **({} if lv == 0 else dict(variant="from-left")))
        t.save()
        return s

    def heatmap(self, title, risks, axes=("Вероятность", "Влияние"), **kw):
        """Карта рисков 5×5. risks: [(риск, вероятность 1–5, влияние 1–5, владелец)]; номера ставятся сами.
        Справа список рисков по убыванию оценки."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        g_size = min(bot - top - 0.62, 5.2)
        cell = g_size / 5
        gx, gy = x0 + 0.75, top
        grid = s.shapes.add_group_shape(); grid.name = "Сетка рисков"
        for i in range(5):           # i: влияние сверху вниз 5..1
            for j in range(5):       # j: вероятность слева направо 1..5
                sc = (5 - i) * (j + 1)
                col = (mix(S["good"], S["bg"], 0.72) if sc <= 4 else mix(S["warn"], S["bg"], 0.62) if sc <= 9
                       else mix(mix(S["warn"], S["bad"], 0.5), S["bg"], 0.45) if sc <= 14 else mix(S["bad"], S["bg"], 0.3))
                self.box(grid, gx + j * cell, gy + i * cell, cell - 0.04, cell - 0.04, fill=col, radius=0)
        for k in range(5):
            self.text(s, gx + k * cell, gy + g_size + 0.04, cell, 0.26, str(k + 1), 11, S["muted"], align="c")
            self.text(s, gx - 0.3, gy + k * cell, 0.25, cell, str(5 - k), 11, S["muted"], align="r", anchor="m")
        self.text(s, gx, gy + g_size + 0.3, g_size, 0.28, axes[0] + " →", 12, S["ink"], bold=True, align="c")
        lab = self.text(s, x0 - 1.6 + 0.2, gy + g_size / 2 - 0.15, 3.2, 0.3, axes[1] + " →", 12, S["ink"], bold=True, align="c")
        lab.rotation = 270
        order = sorted(range(len(risks)), key=lambda i: -risks[i][1] * risks[i][2])
        num = {i: k + 1 for k, i in enumerate(order)}
        pins, seen = [], {}
        d = min(0.36, cell * 0.42)
        for i, r in enumerate(risks):
            lk, im = r[1], r[2]
            slot_ = seen.get((lk, im), 0); seen[(lk, im)] = slot_ + 1
            cx = gx + (lk - 1) * cell + cell / 2 - 0.02 + (slot_ % 2) * (d * 1.1) - (d * 0.55 if seen[(lk, im)] > 1 or slot_ else 0)
            cy = gy + (5 - im) * cell + cell / 2 - 0.02 + (slot_ // 2) * d * 1.1
            o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - d / 2), Inches(cy - d / 2), Inches(d), Inches(d))
            o.fill.solid(); o.fill.fore_color.rgb = rgb(S["ink"]); o.line.color.rgb = rgb(S["bg"]); o.line.width = Pt(1); o.shadow.inherit = False
            tf = o.text_frame; tf.text = str(num[i])
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            ru = p.runs[0]; ru.font.size = Pt(10.5); ru.font.bold = True; ru.font.name = S["body"]; ru.font.color.rgb = rgb(S["bg"])
            o.name = f"Риск {num[i]}"
            pins.append(o)
        lx = gx + g_size + 0.7
        rh = min(0.62, (bot - top) / max(1, len(risks)))
        rows = []
        for k, i in enumerate(order):
            r = risks[i]
            y = top + k * rh
            g = s.shapes.add_group_shape(); g.name = f"Риск {k + 1}: строка"
            self.text(g, lx, y, 0.4, rh, str(k + 1), 13, self.acc, bold=True, anchor="m")
            self.text(g, lx + 0.45, y + 0.04, W - M - lx - 1.35, rh - 0.08,
                      [(r[0], dict(size=13, color=S["ink"])), ((r[3] if len(r) > 3 else ""), dict(size=10.5, color=S["muted"]))], anchor="m", spacing=1.0)
            sc = r[1] * r[2]
            colsc = S["good"] if sc <= 4 else S["warn"] if sc <= 9 else S["bad"]
            b = self.box(g, W - M - 0.62, y + rh / 2 - 0.16, 0.62, 0.32, fill=colsc, radius=0)
            tf = b.text_frame; tf.text = str(sc)
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            ru = p.runs[0]; ru.font.size = Pt(11); ru.font.bold = True; ru.font.name = S["body"]; ru.font.color.rgb = rgb(self.on(colsc))
            self.line(g, lx, y + rh, W - M, y + rh, S["line"], 0.5)
            rows.append(g)
        t = motion.Timeline(s); t.add(grid, "fade_in", "after", dur=0.4)
        for k, p_ in enumerate(pins): t.add(p_, "zoom_in", "after" if k == 0 else "with", delay=k * 0.08, dur=0.3)
        for k, g in enumerate(rows): t.add(g, "fade_in", "after" if k == 0 else "with", delay=k * 0.06, dur=0.3)
        t.save()
        return s

    # ---------- решения ----------
    def decisions(self, title, items, by_click=None, **kw):
        """Что нужно решить сегодня. items: [(вопрос, рекомендация, что просим: «Утвердить», «Обсудить», «Принять к сведению»[, цена вопроса])].
        По умолчанию до трёх решений идут по клику, прошлое бледнеет."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        n = len(items)
        h = min(1.5, (bot - top) / n)
        rw = 2.9
        rows = []
        for i, it in enumerate(items):
            q, rec, ask = it[0], it[1], it[2]
            impact = it[3] if len(it) > 3 else ""
            y = top + i * h
            g = s.shapes.add_group_shape(); g.name = f"Решение {i + 1}"
            self.line(g, x0, y, W - M, y, S["ink"] if i == 0 else S["line"], 1.25 if i == 0 else 0.75)
            c = g.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x0), Inches(y + 0.2), Inches(0.5), Inches(0.5))
            c.fill.solid(); c.fill.fore_color.rgb = rgb(S["accent"]); c.line.fill.background(); c.shadow.inherit = False
            tf = c.text_frame; tf.text = str(i + 1)
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            r = p.runs[0]; r.font.size = Pt(14); r.font.bold = True; r.font.name = S["body"]; r.font.color.rgb = rgb(S["accent_ink"])
            tx = x0 + 0.75
            self.text(g, tx, y + 0.18, W - M - tx - rw - 0.3, h - 0.3,
                      [(q, dict(**self.head(17), color=S["ink"], after=4)), ("Рекомендация: " + rec, dict(size=13.5, color=S["muted"]))], spacing=1.1)
            ax = W - M - rw
            tag = self.box(g, ax, y + 0.22, rw, 0.4, line=self.acc, lw=1.25, radius=0)
            tf = tag.text_frame; tf.text = ask.upper(); tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            r = p.runs[0]; r.font.size = Pt(11); r.font.bold = True; r.font.name = S["body"]; r.font.color.rgb = rgb(self.acc)
            if impact: self.text(g, ax, y + 0.72, rw, h - 0.8, impact, 12, S["muted"], align="c", spacing=1.1)
            rows.append(g)
        if by_click is None: by_click = n <= 3
        if by_click: motion.dim_previous(s, rows)
        else: motion.cascade(s, rows, "fade_in", step=0.12, dur=0.4)
        return s

    # ---------- банк, юристы ----------
    def tombstones(self, title, deals, cols=4, **kw):
        """Завершённые сделки карточками. deals: [(клиент, сделка, сумма, дата, роль)]."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        n = len(deals)
        cols = min(cols, n)
        rows = -(-n // cols)
        gap = 0.25
        w = (W - M - x0 - gap * (cols - 1)) / cols
        h = (bot - top - gap * (rows - 1)) / rows
        tiles = []
        for i, (client, deal, value, date, role) in enumerate(deals):
            x, y = x0 + (i % cols) * (w + gap), top + (i // cols) * (h + gap)
            g = s.shapes.add_group_shape(); g.name = f"Сделка {i + 1}"
            self.box(g, x, y, w, h, fill=S["card"] if S["card"] != S["bg"] else S["bg"], line=S["ink"], lw=0.75, radius=0)
            self.text(g, x + 0.2, y + 0.18, w - 0.4, 0.5, client, **self.head(15), color=S["ink"], align="c", spacing=1.0)
            self.text(g, x + 0.2, y + 0.7, w - 0.4, h * 0.3, deal, 11.5, S["muted"], align="c", spacing=1.1)
            self.line(g, x + w / 2 - 0.4, y + h * 0.55, x + w / 2 + 0.4, y + h * 0.55, S["accent"], 1.5)
            self.text(g, x + 0.2, y + h * 0.58, w - 0.4, 0.5, value, **self.head(self.fit(value, w - 0.4, 1, 22)), color=S["ink"], align="c")
            self.text(g, x + 0.2, y + h - 0.62, w - 0.4, 0.5, [(role.upper(), dict(size=9.5, bold=True, color=self.acc)), (date, dict(size=10.5, color=S["muted"]))],
                      align="c", spacing=1.05)
            tiles.append(g)
        motion.stagger_grid(s, tiles, cols=cols, effect="fade_in", step=0.08, dur=0.4)
        return s

    def bios(self, title, people, **kw):
        """Команда проекта с опытом. people: [(имя, роль, [факты])]. Вместо фото серая плашка с инициалами."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        n = len(people)
        gap = 0.35
        w = (W - M - x0 - gap * (n - 1)) / n
        ph = min(1.7, (bot - top) * 0.36)
        cards = []
        for i, (name, role, facts) in enumerate(people):
            x = x0 + i * (w + gap)
            g = s.shapes.add_group_shape(); g.name = name
            b = self.box(g, x, top, min(w, ph * 0.85), ph, fill=mix(S["line"], S["bg"], 0.3), radius=0, name="Место для фото")
            tf = b.text_frame; tf.text = "".join(p_[0] for p_ in name.split()[:2]); tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
            r = p.runs[0]; r.font.size = Pt(26); r.font.name = S["head"]; r.font.color.rgb = rgb(S["muted"])
            y = top + ph + 0.2
            self.text(g, x, y, w, 0.4, name, **self.head(17), color=S["ink"])
            self.text(g, x, y + 0.42, w, 0.55, role, 12.5, self.acc, bold=True, spacing=1.05)
            self.text(g, x, y + 1.0, w, bot - y - 1.0, ["— " + f for f in facts], 12, S["muted"], spacing=1.12, after=4)
            cards.append(g)
        motion.cascade(s, cards, "fade_in", step=0.12, dur=0.4)
        return s

    def fees(self, title, rows, total=None, header=("Этап", "Что входит", "Срок", "Стоимость", "Порядок оплаты"), notes=(), widths=None, **kw):
        """Стоимость работ по этапам. rows: [(этап, что входит, срок, стоимость, порядок оплаты)]; total: строка «Итого».
        notes: допущения мелким шрифтом под таблицей."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        out = [list(r) for r in rows]
        bold = ()
        if total:
            out.append(list(total)); bold = (len(out),)
        nb = 0.32 * len(notes)
        rh = min(0.7, (bot - top - nb - 0.1) / (len(out) + 1))
        gf = self._grid(s, x0, top, W - M - x0, list(header), out, widths=widths or [2.2, 4.6, 1.6, 1.8, 2.2], align=["l", "l", "l", "r", "l"],
                        size=12.5, rh=rh, bold_rows=bold, rule_rows=bold)
        if notes:
            self.text(s, x0, bot - nb, W - M - x0, nb, [f"{'*' * (i + 1)} {t}" for i, t in enumerate(notes)], 10.5, S["muted"], spacing=1.05)
        motion.Timeline(s).add(gf, "fade_in", "after", dur=0.4).save()
        return s

    def briefing(self, title, changed, affected, todo, effective=None, risk=None,
                 labels=("Что изменилось", "Кого касается", "Что сделать"), **kw):
        """Изменение закона или правил на одном слайде: три колонки и строка «вступает в силу» с риском (по клику)."""
        S = self.S
        s, x0, top, bot = self._frame(title, **kw)
        band = 0.62 if (effective or risk) else 0
        gap = 0.3
        w = (W - M - x0 - 2 * gap) / 3
        h = bot - top - (band + 0.25 if band else 0)
        cols = []
        for i, (lab, items) in enumerate(zip(labels, (changed, affected, todo))):
            x = x0 + i * (w + gap)
            g = s.shapes.add_group_shape(); g.name = lab
            self.box(g, x, top, w, h, fill=S["card"], line=None if S["card"] != S["bg"] else S["line"])
            self.text(g, x + 0.3, top + 0.25, 0.6, 0.5, f"{i + 1}", **self.head(24), color=self.acc)
            self.text(g, x + 0.85, top + 0.3, w - 1.1, 0.5, lab, **self.head(17), color=S["ink"])
            self.text(g, x + 0.3, top + 0.95, w - 0.6, h - 1.1, ["— " + t for t in items], 13.5, S["ink"], spacing=1.15, after=6)
            cols.append(g)
        t = motion.cascade(s, cols, "fade_in", step=0.15, dur=0.4, timeline=motion.Timeline(s))
        if band:
            g = s.shapes.add_group_shape(); g.name = "Срок и риск"
            yb = bot - band
            self.box(g, x0, yb, W - M - x0, band, fill=S["tint"], radius=0)
            self.box(g, x0, yb, 0.07, band, fill=S["accent"], radius=0)
            runs = []
            if effective: runs += [("Вступает в силу: ", dict(color=S["muted"])), (effective, dict(bold=True))]
            if risk: runs += [("      Риск: ", dict(color=S["muted"])), (risk, dict(bold=True, color=S["bad"]))]
            self.rich(g, x0 + 0.3, yb, W - M - x0 - 0.5, band, runs, 14.5, anchor="m")
            t.add(g, "wipe_in", "click", dur=0.45, variant="from-left")
        t.save()
        return s

    def disclaimer(self, title, paragraphs, **kw):
        """Важная информация мелким шрифтом в две колонки: ограничения, допущения, оговорки. Текст даёт юрист пользователя."""
        S = self.S
        s, x0, top, bot = self._frame(title, size=24, **kw)
        half = (len(paragraphs) + 1) // 2
        w = (W - M - x0 - 0.5) / 2
        for k, part in enumerate((paragraphs[:half], paragraphs[half:])):
            if part: self.text(s, x0 + k * (w + 0.5), top, w, bot - top, list(part), 11, S["muted"], spacing=1.15, after=8)
        return s

    # ---------- проверка ----------
    def lint(self):
        """Заголовки, похожие на ярлык темы, а не на вывод: короче четырёх слов и без цифр."""
        bad = []
        for i, sl in enumerate(self.prs.slides, 1):
            t = sl.shapes.title.text_frame.text if sl.shapes.title is not None else ""
            if t and len(t.split()) < 4 and not re.search(r"\d", t):
                bad.append(f"слайд {i}: «{t}» — это тема, а не вывод")
        return bad

    def save(self, path):
        for w_ in self.lint(): print("заголовок:", w_, file=sys.stderr)
        return super().save(path)
