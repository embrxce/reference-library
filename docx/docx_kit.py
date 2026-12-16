"""Набор для деловых документов Word: стили в файле, поля, колонтитулы, оглавление, таблицы, подписи, реквизиты.

    import sys; sys.path.insert(0, "pptx-reference-library/docx")
    from docx_kit import Doc, STYLES
    d = Doc(STYLES["business"], company="ООО «Вектор»")
    d.title_page("Отчёт о работе отдела продаж", "за ноябрь 2026 года", "Ташкент, 2026")
    d.toc()
    d.h1("Итоги месяца")
    d.p("Выручка выросла на 12 % к октябрю.")
    d.table(["Показатель", "План", "Факт"], [["Выручка", "100", "112"]], caption="Ключевые показатели", num_cols=[1, 2])
    d.save("report.docx")

Все стили (Normal, Heading 1–3, Title, Caption, списки, таблицы) задаются в самом файле: в Word их можно
поменять один раз для всего документа. Номера страниц, оглавление и номера таблиц и рисунков — поля Word:
они пересчитываются при открытии (Word спросит «Обновить поля?», ответь «Да») или по F9.
"""
import copy, datetime, io, pathlib, re
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Pt, RGBColor

# Стиль документа: шрифты, кегли, цвета, поля. Для документов, которые уходят наружу в .docx,
# надёжнее системные шрифты (Arial, Calibri, Times New Roman): у получателя они точно есть.
STYLES = {
    # ГОСТ Р 7.0.97-2016: поля 20/10/20/20 мм (левое 30 для подшивки), Times New Roman 14, интервал 1–1,5, абзац 1,25 см
    "gost":     dict(body="Times New Roman", head="Times New Roman", size=14, h1=14, h2=14, h3=14, ink="000000", accent="000000",
                     muted="404040", line="000000", fill="FFFFFF", margins=(20, 10, 20, 30), spacing=1.15, indent=1.25,
                     justify=True, head_bold=True, head_caps_h1=True, center_h1=True, table_size=12),
    # Деловой современный: Arial, синий акцент, заголовки без засечек
    "business": dict(body="Arial", head="Arial", size=11, h1=16, h2=13, h3=11.5, ink="1A1A1A", accent="1F4FD8",
                     muted="5F6673", line="C9CED6", fill="EEF2FA", margins=(20, 15, 20, 25), spacing=1.15, indent=0,
                     justify=False, head_bold=True, table_size=10),
    # Консалтинг: засечки в заголовках, тёмно-синий, строгие таблицы
    "consulting": dict(body="Calibri", head="Cambria", size=11, h1=18, h2=14, h3=12, ink="1B1F24", accent="0B2E59",
                       muted="5B6470", line="BFC5CD", fill="EDF1F6", margins=(22, 18, 22, 22), spacing=1.15, indent=0,
                       justify=False, head_bold=True, table_size=10),
    # Тёплый для клиента: КП, письма, предложения
    "warm":     dict(body="Calibri", head="Calibri", size=11, h1=18, h2=13.5, h3=11.5, ink="2B2522", accent="B8502C",
                     muted="7A6E66", line="E0D5C8", fill="F7F1EA", margins=(20, 18, 20, 20), spacing=1.2, indent=0,
                     justify=False, head_bold=True, table_size=10),
    # Технический: ТЗ, регламенты, инструкции; изумрудный акцент и моноширинный для кода
    "tech":     dict(body="Arial", head="Arial", size=10.5, h1=15, h2=12.5, h3=11, ink="1B2524", accent="00866F",
                     muted="5F6B6A", line="CBD8D5", fill="EEF6F4", margins=(20, 15, 20, 25), spacing=1.15, indent=0,
                     justify=False, head_bold=True, table_size=9.5, mono="Consolas"),
}


def rgb(h):
    return RGBColor.from_string(h.upper())


def _set_fonts(rpr_owner, name):
    rpr = rpr_owner.get_or_add_rPr() if hasattr(rpr_owner, "get_or_add_rPr") else rpr_owner
    f = rpr.find(qn("w:rFonts"))
    if f is None:
        f = OxmlElement("w:rFonts"); rpr.insert(0, f)
    for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"): f.set(qn(k), name)


def _shade(el, color):
    pr = el.get_or_add_tcPr() if hasattr(el, "get_or_add_tcPr") else el.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), color)
    pr.append(shd)


def _borders(cell, top=None, bottom=None, left=None, right=None):
    """Границы ячейки: значение — (толщина в восьмых пункта, цвет) или None для «нет»."""
    tcPr = cell._tc.get_or_add_tcPr()
    b = tcPr.find(qn("w:tcBorders"))
    if b is None:
        b = OxmlElement("w:tcBorders"); tcPr.append(b)
    for side, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        e = OxmlElement(f"w:{side}")
        if v:
            e.set(qn("w:val"), "single"); e.set(qn("w:sz"), str(v[0])); e.set(qn("w:color"), v[1])
        else:
            e.set(qn("w:val"), "nil")
        b.append(e)


def field(paragraph, code, placeholder=""):
    """Поле Word (PAGE, NUMPAGES, TOC, SEQ…): begin, instr, separate, результат, end."""
    def run(kind=None, text=None):
        r = paragraph.add_run()
        if kind:
            fc = OxmlElement("w:fldChar"); fc.set(qn("w:fldCharType"), kind)
            if kind == "begin": fc.set(qn("w:dirty"), "true")
            r._r.append(fc)
        if text is not None:
            t = OxmlElement("w:instrText"); t.set(qn("xml:space"), "preserve"); t.text = text; r._r.append(t)
        return r
    run("begin"); run(text=f" {code} "); run("separate")
    res = paragraph.add_run(placeholder)
    run("end")
    return res


class Doc:
    def __init__(self, style, company="Название организации", landscape=False, size=None):
        self.S = dict(style)
        if size: self.S["size"] = size; self.S["table_size"] = min(self.S["table_size"], size - 1)
        self.S.setdefault("mono", "Consolas")
        self.company = company
        self.d = Document()
        self._page(landscape)
        self._styles()
        self.tables = self.figures = 0
        s = self.d.settings.element
        upd = OxmlElement("w:updateFields"); upd.set(qn("w:val"), "true"); s.append(upd)     # поля обновятся при открытии

    # ---------- страница и стили ----------
    def _page(self, landscape):
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        if landscape:
            sec.orientation = WD_ORIENT.LANDSCAPE
            sec.page_width, sec.page_height = sec.page_height, sec.page_width
        t, r, b, l = self.S["margins"]
        sec.top_margin, sec.right_margin, sec.bottom_margin, sec.left_margin = Cm(t / 10), Cm(r / 10), Cm(b / 10), Cm(l / 10)
        sec.header_distance = sec.footer_distance = Cm(1.0)

    @property
    def width(self):
        sec = self.d.sections[-1]
        return sec.page_width - sec.left_margin - sec.right_margin

    def _styles(self):
        S, st = self.S, self.d.styles
        n = st["Normal"]
        n.font.name, n.font.size = S["body"], Pt(S["size"])
        n.font.color.rgb = rgb(S["ink"])
        _set_fonts(n.element, S["body"])
        pf = n.paragraph_format
        pf.line_spacing = S["spacing"]
        pf.space_after = Pt(0 if S["indent"] else 6)
        pf.first_line_indent = Cm(S["indent"]) if S["indent"] else None
        if S["justify"]: pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.widow_control = True
        for lvl in (1, 2, 3):
            h = st[f"Heading {lvl}"]
            h.font.name, h.font.size, h.font.bold = S["head"], Pt(S[f"h{lvl}"]), S["head_bold"]
            h.font.italic = False
            h.font.color.rgb = rgb(S["accent"] if lvl < 3 or S["accent"] == "000000" else S["ink"])
            h.font.all_caps = bool(S.get("head_caps_h1")) and lvl == 1
            _set_fonts(h.element, S["head"])
            hp = h.paragraph_format
            hp.space_before, hp.space_after = Pt({1: 18, 2: 12, 3: 10}[lvl]), Pt({1: 8, 2: 6, 3: 4}[lvl])
            hp.keep_with_next = True
            hp.first_line_indent = Cm(S["indent"]) if (S["indent"] and lvl > 1) else None
            hp.alignment = WD_ALIGN_PARAGRAPH.CENTER if (S.get("center_h1") and lvl == 1) else WD_ALIGN_PARAGRAPH.LEFT
            hp.line_spacing = 1.0
        t = st["Title"]
        t.font.name, t.font.size, t.font.bold, t.font.color.rgb = S["head"], Pt(S["h1"] + 10), True, rgb(S["ink"])
        _set_fonts(t.element, S["head"])
        t.paragraph_format.space_after = Pt(6)
        pPr = t.element.get_or_add_pPr()
        for x in pPr.findall(qn("w:pBdr")): pPr.remove(x)
        c = st["Caption"]
        c.font.name, c.font.size, c.font.bold, c.font.italic = S["body"], Pt(max(9, S["size"] - 2)), False, False
        c.font.color.rgb = rgb(S["muted"] if S["accent"] != "000000" else "000000")
        _set_fonts(c.element, S["body"])
        c.paragraph_format.first_line_indent = None
        c.paragraph_format.space_before, c.paragraph_format.space_after = Pt(6), Pt(4)
        c.paragraph_format.keep_with_next = True
        for name in ("List Bullet", "List Number"):
            l = st[name]
            l.font.name = S["body"]; _set_fonts(l.element, S["body"])
            l.paragraph_format.first_line_indent = None
            l.paragraph_format.space_after = Pt(3)
        if "Quote" in [s.name for s in st]:
            q = st["Quote"]
            q.font.color.rgb = rgb(S["muted"]); q.font.italic = False

    # ---------- колонтитулы ----------
    def header_footer(self, left=None, right=None, first_page=False):
        """Слева в колонтитуле организация или название документа, справа «стр. N из M». first_page=False: на титуле пусто."""
        S = self.S
        for sec in self.d.sections:
            sec.different_first_page_header_footer = not first_page
            hp = sec.header.paragraphs[0]
            hp.text = ""
            r = hp.add_run(left or self.company); r.font.size = Pt(8.5); r.font.color.rgb = rgb(S["muted"])
            fp = sec.footer.paragraphs[0]
            fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            for t in ([right + "   "] if right else []):
                r = fp.add_run(t); r.font.size = Pt(8.5); r.font.color.rgb = rgb(S["muted"])
            for part in ("стр. ", ("PAGE", "1"), " из ", ("NUMPAGES", "1")):
                if isinstance(part, tuple):
                    r = field(fp, part[0], part[1])
                else:
                    r = fp.add_run(part)
                r.font.size = Pt(8.5); r.font.color.rgb = rgb(S["muted"])
            if S["accent"] != "000000":
                pPr = hp._p.get_or_add_pPr()
                bd = OxmlElement("w:pBdr"); bt = OxmlElement("w:bottom")
                for k, v in (("w:val", "single"), ("w:sz", "4"), ("w:space", "4"), ("w:color", S["line"])): bt.set(qn(k), v)
                bd.append(bt); pPr.append(bd)

    # ---------- текст ----------
    def p(self, text="", bold_lead=None, size=None, color=None, align=None, after=None, italic=False, style=None, indent=None):
        """Абзац. bold_lead: начало абзаца полужирным («Вывод.» и дальше текст). text может содержать **жирное**."""
        par = self.d.add_paragraph(style=style)
        if bold_lead:
            r = par.add_run(bold_lead + " "); r.bold = True
            if size: r.font.size = Pt(size)
        for i, chunk in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
            if not chunk: continue
            r = par.add_run(chunk); r.bold = bool(i % 2); r.italic = italic
            if size: r.font.size = Pt(size)
            if color: r.font.color.rgb = rgb(color)
        if align: par.alignment = {"l": WD_ALIGN_PARAGRAPH.LEFT, "c": WD_ALIGN_PARAGRAPH.CENTER, "r": WD_ALIGN_PARAGRAPH.RIGHT, "j": WD_ALIGN_PARAGRAPH.JUSTIFY}[align]
        if after is not None: par.paragraph_format.space_after = Pt(after)
        if indent is not None: par.paragraph_format.first_line_indent = Cm(indent) if indent else Cm(0)
        return par

    def h1(self, t): return self.d.add_heading(t, 1)
    def h2(self, t): return self.d.add_heading(t, 2)
    def h3(self, t): return self.d.add_heading(t, 3)

    def bullets(self, items, numbered=False):
        out = []
        for it in items:
            par = self.d.add_paragraph(style="List Number" if numbered else "List Bullet")
            for i, chunk in enumerate(re.split(r"\*\*(.+?)\*\*", it)):
                if chunk: r = par.add_run(chunk); r.bold = bool(i % 2)
            out.append(par)
        return out

    def page_break(self):
        self.d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def spacer(self, pt=6):
        par = self.d.add_paragraph(); par.paragraph_format.space_after = Pt(0)
        par.paragraph_format.line_spacing = Pt(pt); return par

    # ---------- титул, оглавление, грифы ----------
    def title_page(self, title, subtitle="", place_year="", kind=None, meta=()):
        """Титульный лист: организация сверху, название по центру страницы, место и год снизу. meta: [(подпись, значение)]."""
        S = self.S
        self.p(self.company, size=S["size"], color=S["muted"], align="c" if S["accent"] == "000000" else "l", indent=0)
        for _ in range(7): self.spacer(14)
        if kind:
            self.p(kind.upper(), size=10, color=S["accent"], align="l" if S["accent"] != "000000" else "c", indent=0, after=4).runs[0].bold = True
        t = self.d.add_paragraph(title, style="Title")
        if S["accent"] == "000000": t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if subtitle:
            self.p(subtitle, size=S["size"] + 3, color=S["muted"], align="c" if S["accent"] == "000000" else "l", indent=0, after=18)
        if S["accent"] != "000000":
            bar = self.d.add_paragraph(); bar.paragraph_format.space_after = Pt(18)
            r = bar.add_run("━━━━━━"); r.font.color.rgb = rgb(S["accent"]); r.font.size = Pt(12)
        if meta:
            tb = self.d.add_table(rows=len(meta), cols=2)
            for i, (k, v) in enumerate(meta):
                a, b = tb.cell(i, 0), tb.cell(i, 1)
                a.text, b.text = k, v
                for c, col in ((a, S["muted"]), (b, S["ink"])):
                    for r in c.paragraphs[0].runs: r.font.size = Pt(10); r.font.color.rgb = rgb(col)
                    c.paragraphs[0].paragraph_format.first_line_indent = Cm(0)
            self.fix_widths(tb, [Cm(4.5), self.width - Cm(4.5)])
        for _ in range(9 if not meta else 5): self.spacer(14)
        if place_year: self.p(place_year, color=S["muted"], align="c", indent=0)
        self.page_break()

    def toc(self, title="Содержание", levels="1-2"):
        S = self.S
        h = self.p(title, size=S["h1"], bold_lead=None, indent=0, after=10)
        h.runs[0].bold = True; h.runs[0].font.name = S["head"]
        if S.get("center_h1"): h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        par = self.d.add_paragraph()
        r = field(par, f'TOC \\o "{levels}" \\h \\z \\u', "Оглавление появится после обновления полей: правая кнопка → «Обновить поле» или F9.")
        r.font.color.rgb = rgb(S["muted"])
        self._toc = (par, r, int(levels.split("-")[-1]))
        self.page_break()

    def _fill_toc(self, path):
        """Подставляет в поле TOC готовый текст оглавления с номерами страниц (по пробному рендеру в LibreOffice).
        Word всё равно пересоберёт оглавление при открытии; это нужно, чтобы файл сразу выглядел законченным."""
        import shutil, subprocess, tempfile
        par, res, depth = self._toc
        heads = [(int(p.style.name[-1]), p.text) for p in self.d.paragraphs if p.style.name.startswith("Heading") and p.style.name[-1].isdigit() and int(p.style.name[-1]) <= depth and p.text.strip()]
        pages = {}
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        if exe:
            try:
                import pymupdf
                with tempfile.TemporaryDirectory() as tmp:
                    subprocess.run([exe, f"-env:UserInstallation=file://{tmp}/p", "--headless", "--convert-to", "pdf", "--outdir", tmp, str(path)], capture_output=True, timeout=300)
                    pdf = pathlib.Path(tmp, pathlib.Path(path).stem + ".pdf")
                    with pymupdf.open(pdf) as doc:
                        texts = [" ".join(pg.get_text().split()) for pg in doc]
                    start = 0
                    for lvl, h in heads:
                        key = " ".join(h.split())[:40]
                        for i in range(max(start, 1), len(texts)):
                            if key in texts[i] and "Содержание" not in texts[i][:40]:
                                pages[(lvl, h)] = i + 1; start = i; break
            except Exception:
                pages = {}
        # результат поля: первая строка в абзаце поля, остальные — новыми абзацами до fldChar end
        S = self.S
        end_run = par.runs[-1]
        res.text = ""
        tab_pos = int(self.width / 635)                          # EMU → twips
        def entry(p, lvl, h):
            pPr = p._p.get_or_add_pPr()
            tabs = OxmlElement("w:tabs"); t = OxmlElement("w:tab")
            for k, v in (("w:val", "right"), ("w:leader", "dot"), ("w:pos", str(tab_pos))): t.set(qn(k), v)
            tabs.append(t); pPr.append(tabs)
            p.paragraph_format.left_indent = Cm(0.6 * (lvl - 1)); p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_after = Pt(3)
        if not heads: return
        lvl, h = heads[0]
        entry(par, lvl, h)
        res.text = f"{h}\t{pages.get((lvl, h), '')}"; res.font.color.rgb = rgb(S["ink"])
        res.bold = lvl == 1
        anchor = par
        for lvl, h in heads[1:]:
            new = copy.deepcopy(par._p)
            for x in list(new):
                if x.tag != qn("w:pPr"): new.remove(x)
            anchor._p.addnext(new)
            from docx.text.paragraph import Paragraph
            np_ = Paragraph(new, par._parent)
            for x in np_._p.findall(qn("w:pPr")): pass
            np_.paragraph_format.left_indent = Cm(0.6 * (lvl - 1))
            r = np_.add_run(f"{h}\t{pages.get((lvl, h), '')}"); r.bold = lvl == 1
            anchor = np_
        # перенести fldChar end в последний абзац
        end_r = end_run._r
        end_r.getparent().remove(end_r)
        anchor._p.append(end_r)

    def approve(self, who="Генеральный директор", name="И. О. Фамилия", date="«___» __________ 2026 г.", word="УТВЕРЖДАЮ"):
        """Гриф утверждения справа вверху."""
        tb = self.d.add_table(rows=1, cols=2)
        tb.alignment = WD_TABLE_ALIGNMENT.RIGHT
        c = tb.cell(0, 1)
        lines = [word, who, self.company, f"__________ {name}", date]
        c.text = ""
        for i, ln in enumerate(lines):
            par = c.paragraphs[0] if i == 0 else c.add_paragraph()
            par.paragraph_format.first_line_indent = Cm(0); par.paragraph_format.space_after = Pt(0)
            r = par.add_run(ln); r.bold = i == 0
        self.fix_widths(tb, [self.width * 0.52, self.width * 0.48])
        self.spacer(10)
        return tb

    def signatures(self, rows, title=None):
        """Подписи: [(должность, расшифровка)]: должность слева, линия, И. О. Фамилия справа."""
        if title: self.p(title, bold_lead=None).runs[0].bold = True
        tb = self.d.add_table(rows=len(rows), cols=3)
        for i, (pos, name) in enumerate(rows):
            for j, t in enumerate((pos, "____________________", name)):
                c = tb.cell(i, j); c.text = t
                par = c.paragraphs[0]; par.paragraph_format.first_line_indent = Cm(0); par.paragraph_format.space_before = Pt(14)
                if j == 2: par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                if j == 1: par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.fix_widths(tb, [self.width * k for k in (0.44, 0.27, 0.29)])
        return tb

    def requisites(self, lines, right=False, size=None):
        """Блок реквизитов (адресат, бланк): строки без отступа и интервалов."""
        out = []
        for i, ln in enumerate(lines):
            par = self.p(ln, indent=0, after=0, size=size, align="r" if right else None)
            if right: par.paragraph_format.left_indent = Cm(9); par.alignment = WD_ALIGN_PARAGRAPH.LEFT
            out.append(par)
        self.spacer(8)
        return out

    def letterhead(self, name, lines, accent_bar=True):
        """Шапка бланка: название организации крупно, реквизиты мелко, черта."""
        S = self.S
        par = self.p(name, size=16, color=S["accent"] if S["accent"] != "000000" else S["ink"], indent=0, after=0)
        par.runs[0].bold = True
        self.p("  ·  ".join(lines), size=8.5, color=S["muted"], indent=0, after=2)
        if accent_bar:
            pPr = par._p.get_or_add_pPr()
        line = self.d.add_paragraph(); line.paragraph_format.space_after = Pt(14)
        pPr = line._p.get_or_add_pPr()
        bd = OxmlElement("w:pBdr"); bt = OxmlElement("w:top")
        for k, v in (("w:val", "single"), ("w:sz", "12"), ("w:space", "1"), ("w:color", S["accent"] if S["accent"] != "000000" else "000000")): bt.set(qn(k), v)
        bd.append(bt); pPr.append(bd)

    # ---------- таблицы и блоки ----------
    def caption(self, kind, text, above=True):
        """«Таблица 1 – Название» над таблицей слева; «Рисунок 1 – Название» под рисунком по центру (ГОСТ 7.32)."""
        par = self.d.add_paragraph(style="Caption")
        par.add_run(f"{kind} ")
        field(par, f"SEQ {kind} \\* ARABIC", str(self.tables if kind == "Таблица" else self.figures))
        par.add_run(f" – {text}")
        if kind == "Рисунок": par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return par

    def table(self, header, rows, caption=None, widths=None, num_cols=(), total=False, highlight_col=None, size=None, zebra=False):
        """Таблица: шапка с заливкой и повтором на каждой странице, числа по правому краю, итоговая строка полужирным."""
        S = self.S
        size = size or S["table_size"]
        if caption:
            self.tables += 1; self.caption("Таблица", caption)
        tb = self.d.add_table(rows=len(rows) + 1, cols=len(header))
        tb.alignment = WD_TABLE_ALIGNMENT.CENTER
        tb.autofit = False
        gost = S["accent"] == "000000"
        line = (4, S["line"]) if not gost else (4, "000000")
        W = self.width
        widths = widths or [2.2] + [1] * (len(header) - 1)
        self.fix_widths(tb, [W * w_ / sum(widths) for w_ in widths])
        for ri in range(len(rows) + 1):
            row = tb.rows[ri]
            if ri == 0:
                trPr = row._tr.get_or_add_trPr(); h = OxmlElement("w:tblHeader"); h.set(qn("w:val"), "true"); trPr.append(h)
            cant = OxmlElement("w:cantSplit"); row._tr.get_or_add_trPr().append(cant)
            for ci in range(len(header)):
                c = tb.cell(ri, ci)
                c.width = Emu(int(W * widths[ci] / sum(widths)))
                val = header[ci] if ri == 0 else rows[ri - 1][ci]
                c.text = "" if val is None else str(val)
                c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                par = c.paragraphs[0]
                par.paragraph_format.first_line_indent = Cm(0); par.paragraph_format.space_after = Pt(0)
                par.paragraph_format.space_before = Pt(0); par.paragraph_format.line_spacing = 1.0
                par.alignment = WD_ALIGN_PARAGRAPH.RIGHT if (ci in num_cols and ri > 0) else (WD_ALIGN_PARAGRAPH.CENTER if ri == 0 and ci > 0 else WD_ALIGN_PARAGRAPH.LEFT)
                is_total = total and ri == len(rows)
                for r in par.runs:
                    r.font.size = Pt(size); r.bold = ri == 0 or is_total
                    r.font.color.rgb = rgb("FFFFFF" if (ri == 0 and not gost) else S["ink"])
                if ri == 0:
                    _shade(c._tc, S["accent"] if not gost else "E7E7E7")
                elif highlight_col is not None and ci == highlight_col:
                    _shade(c._tc, S["fill"])
                elif zebra and ri % 2 == 0:
                    _shade(c._tc, "F6F7F9")
                if gost:
                    _borders(c, line, line, line, line)
                else:
                    _borders(c, top=(8, S["ink"]) if is_total else None, bottom=line, left=None, right=None)
                mar = c._tc.get_or_add_tcPr(); m = OxmlElement("w:tcMar")
                for side, v in (("top", 50), ("bottom", 50), ("left", 90), ("right", 90)):
                    e = OxmlElement(f"w:{side}"); e.set(qn("w:w"), str(v)); e.set(qn("w:type"), "dxa"); m.append(e)
                mar.append(m)
        self.spacer(8)
        return tb

    @staticmethod
    def fix_widths(tb, widths):
        """Фиксированная ширина столбцов (в EMU): иначе LibreOffice и часть версий Word делят поровну."""
        tblPr = tb._tbl.tblPr
        lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
        for col, w_ in zip(tb.columns, widths): col.width = Emu(int(w_))
        for row in tb.rows:
            for c, w_ in zip(row.cells, widths): c.width = Emu(int(w_))

    def callout(self, title, text, color=None):
        """Плашка «Главное», «Важно», «Решение»: одна ячейка с заливкой и полосой слева."""
        S = self.S
        tb = self.d.add_table(rows=1, cols=1)
        c = tb.cell(0, 0); c.width = self.width
        _shade(c._tc, S["fill"] if S["accent"] != "000000" else "F2F2F2")
        _borders(c, left=(24, color or S["accent"]))
        par = c.paragraphs[0]; par.paragraph_format.first_line_indent = Cm(0); par.paragraph_format.space_after = Pt(2)
        r = par.add_run(title); r.bold = True; r.font.color.rgb = rgb(color or S["accent"])
        for chunk in (text if isinstance(text, list) else [text]):
            q = c.add_paragraph(); q.paragraph_format.first_line_indent = Cm(0); q.paragraph_format.space_after = Pt(2)
            for i, part in enumerate(re.split(r"\*\*(.+?)\*\*", chunk)):
                if part: rr = q.add_run(part); rr.bold = bool(i % 2)
        m = c._tc.get_or_add_tcPr(); mar = OxmlElement("w:tcMar")
        for side, v in (("top", 120), ("bottom", 120), ("left", 200), ("right", 200)):
            e = OxmlElement(f"w:{side}"); e.set(qn("w:w"), str(v)); e.set(qn("w:type"), "dxa"); mar.append(e)
        m.append(mar)
        self.spacer(8)
        return tb

    def kpis(self, items):
        """Строка из 3–4 крупных цифр: [(значение, подпись)]. Первая цифра в акценте."""
        S = self.S
        tb = self.d.add_table(rows=2, cols=len(items))
        for j, (v, lab) in enumerate(items):
            a, b = tb.cell(0, j), tb.cell(1, j)
            a.text, b.text = v, lab
            for c in (a, b):
                c.width = Emu(int(self.width / len(items)))
                c.paragraphs[0].paragraph_format.first_line_indent = Cm(0)
                c.paragraphs[0].paragraph_format.space_after = Pt(0)
            ra = a.paragraphs[0].runs[0]; ra.font.size = Pt(24 if len(v) <= 6 or len(items) < 4 else 19); ra.bold = True; ra.font.name = S["head"]
            ra.font.color.rgb = rgb(S["accent"] if j == 0 else S["ink"])
            rb = b.paragraphs[0].runs[0]; rb.font.size = Pt(9); rb.font.color.rgb = rgb(S["muted"])
            _borders(a, top=(12, S["accent"] if j == 0 else S["line"]))
        self.spacer(10)
        return tb

    def status_table(self, header, rows, status_col, caption=None, widths=None):
        """Таблица со светофором: в столбце status_col значения «в графике» / «риск» / «отставание»."""
        colors = {"в графике": "D7F0DD", "выполнено": "D7F0DD", "риск": "FFF1C2", "под контролем": "FFF1C2", "отставание": "F9D3D0", "критично": "F9D3D0"}
        tb = self.table(header, rows, caption=caption, widths=widths)
        for i, row in enumerate(rows, 1):
            c = tb.cell(i, status_col)
            col = colors.get(str(row[status_col]).lower())
            if col: _shade(c._tc, col)
        return tb

    def chart(self, kind, categories, series, caption=None, width_cm=16, height_cm=7, unit="", highlight=-1):
        """График картинкой в цветах документа (matplotlib). Для правки цифр приложи .xlsx с данными."""
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        S = self.S
        accent = "#" + (S["accent"] if S["accent"] != "000000" else "333333")
        grey = "#B7BDC6"
        alt = {"Arial": "Liberation Sans", "Calibri": "Carlito", "Cambria": "Caladea", "Times New Roman": "Liberation Serif"}
        import logging; logging.getLogger("matplotlib.font_manager").setLevel(logging.ERROR)
        plt.rcParams.update({"font.family": [S["body"], alt.get(S["body"], S["body"]), "DejaVu Sans"], "font.size": 9})
        fig, ax = plt.subplots(figsize=(width_cm / 2.54, height_cm / 2.54), dpi=200)
        x = range(len(categories))
        if kind == "bar":
            n = len(series); w = 0.8 / n
            for i, (name, vals) in enumerate(series):
                cols = [accent if (n > 1 and i == n - 1) or (n == 1 and k == (highlight % len(vals))) else grey for k in range(len(vals))]
                bars = ax.bar([k + (i - (n - 1) / 2) * w for k in x], vals, w * 0.9, color=cols, label=name)
                for b_, v in zip(bars, vals):
                    ax.annotate(f"{v:g}{unit}", (b_.get_x() + b_.get_width() / 2, b_.get_height()), ha="center", va="bottom", fontsize=8, xytext=(0, 2), textcoords="offset points")
        elif kind == "line":
            for i, (name, vals) in enumerate(series):
                last = i == len(series) - 1
                ax.plot(list(x), vals, color=accent if last else grey, lw=2.2 if last else 1.6, marker="o", ms=4, label=name)
                ax.annotate(f"{vals[-1]:g}{unit}", (len(vals) - 1, vals[-1]), xytext=(6, 0), textcoords="offset points", va="center", fontsize=8, color=accent if last else "#666")
        elif kind == "hbar":
            name, vals = series[0]
            cols = [accent if k == (highlight % len(vals)) else grey for k in range(len(vals))]
            ax.barh(list(x), vals, color=cols)
            ax.set_yticks(list(x), categories); ax.invert_yaxis()
            for k, v in enumerate(vals): ax.annotate(f"{v:g}{unit}", (v, k), xytext=(3, 0), textcoords="offset points", va="center", fontsize=8)
        if kind != "hbar": ax.set_xticks(list(x), categories)
        for sp in ("top", "right", "left"): ax.spines[sp].set_visible(False)
        ax.spines["bottom"].set_color("#999")
        ax.tick_params(left=False, labelleft=kind == "hbar", colors="#444")
        if len(series) > 1: ax.legend(frameon=False, loc="upper left", ncol=len(series), fontsize=8)
        fig.tight_layout()
        buf = io.BytesIO(); fig.savefig(buf, format="png"); plt.close(fig); buf.seek(0)
        par = self.d.add_paragraph(); par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        par.paragraph_format.first_line_indent = Cm(0); par.paragraph_format.keep_with_next = True
        par.add_run().add_picture(buf, width=Cm(width_cm))
        if caption:
            self.figures += 1; self.caption("Рисунок", caption)
        return par

    def code(self, text):
        S = self.S
        tb = self.d.add_table(rows=1, cols=1); c = tb.cell(0, 0)
        _shade(c._tc, "F4F5F7")
        par = c.paragraphs[0]; par.paragraph_format.first_line_indent = Cm(0)
        r = par.add_run(text); r.font.name = S["mono"]; _set_fonts(r._r, S["mono"]); r.font.size = Pt(9)
        self.spacer(6)

    def save(self, path):
        cp = self.d.core_properties
        cp.author, cp.title, cp.comments = self.company, "", ""
        cp.created = cp.modified = datetime.datetime(2026, 1, 1)
        self.d.save(path)
        if getattr(self, "_toc", None):
            self._fill_toc(path)
            self.d.save(path)
        return path
