"""Набор для деловых таблиц Excel: стили ячеек, «умные» таблицы, формулы, условное форматирование, графики, печать.

    import sys; sys.path.insert(0, "pptx-reference-library/xlsx")
    from xlsx_kit import Book, STYLES
    b = Book(STYLES["blue"], company="ООО «Вектор»")
    ws = b.sheet("Бюджет", "Бюджет проекта «CRM»", "млн сум, без НДС")
    b.table(ws, 4, 1, ["Статья", "План", "Факт", "Откл."], rows, name="Бюджет",
            formats=[None, "money", "money", "money"], inputs=[1, 2], formulas={3: "=C{r}-B{r}"}, total={1: "sum", 2: "sum", 3: "sum"})
    b.readme([("Синие ячейки", "заполняете вы"), ("Чёрные", "считаются формулами")])
    b.save("budget.xlsx")

Правила, которые набор соблюдает сам: ввод отделён от расчёта (синий шрифт и светлая заливка — то, что меняет человек),
никаких чисел внутри формул (ставки и допущения в отдельных ячейках с именами), шапка закреплена, у таблиц есть фильтр,
печать на ширину листа с номерами страниц.
"""
import datetime, pathlib
from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import SeriesLabel
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule, IconSetRule
from openpyxl.styles import Alignment, Border, Font, NamedStyle, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

STYLES = {
    "blue":    dict(font="Arial", accent="1F4FD8", ink="1A1A1A", muted="6B7280", line="D5DAE1", head_fill="1F4FD8", head_ink="FFFFFF", band="F5F7FA", input_fill="FFF8E1", input_ink="0B3DB8"),
    "green":   dict(font="Arial", accent="0E8A5F", ink="10231B", muted="5E6E66", line="D3DED8", head_fill="0E8A5F", head_ink="FFFFFF", band="F3F7F5", input_fill="FFF8E1", input_ink="0B3DB8"),
    "graphite": dict(font="Calibri", accent="2F3B4C", ink="1B1F24", muted="5B6470", line="CDD2D9", head_fill="2F3B4C", head_ink="FFFFFF", band="F4F5F7", input_fill="FFF8E1", input_ink="0B3DB8"),
    "orange":  dict(font="Calibri", accent="E8590C", ink="1F2430", muted="667085", line="DDE1E7", head_fill="1F2430", head_ink="FFFFFF", band="F7F7F8", input_fill="FFF8E1", input_ink="0B3DB8"),
}
FMT = {
    "int": "#,##0", "money": "#,##0", "money1": "#,##0.0", "money2": "#,##0.00", "pct": "0%", "pct1": "0.0%",
    "date": "DD.MM.YYYY", "month": "MMM YY", "num1": "0.0", "num2": "0.00", "text": "@", "delta": "+#,##0;-#,##0;0", "dpct": "+0.0%;-0.0%;0.0%",
    "hours": "0.0",
}


class Book:
    def __init__(self, style, company="Название организации"):
        self.S, self.company = dict(style), company
        self.wb = Workbook()
        self._first = True
        self._styles()

    # ---------- стили ----------
    def _styles(self):
        S = self.S
        thin = Side(style="thin", color=S["line"])
        def ns(name, **kw):
            st = NamedStyle(name=name)
            st.font = kw.get("font", Font(name=S["font"], size=10, color=S["ink"]))
            if "fill" in kw: st.fill = kw["fill"]
            st.border = kw.get("border", Border(bottom=thin))
            st.alignment = kw.get("align", Alignment(vertical="center"))
            if "fmt" in kw: st.number_format = kw["fmt"]
            self.wb.add_named_style(st)
        ns("Шапка", font=Font(name=S["font"], size=10, bold=True, color=S["head_ink"]), fill=PatternFill("solid", fgColor=S["head_fill"]),
           align=Alignment(horizontal="center", vertical="center", wrap_text=True), border=Border())
        ns("Текст")
        ns("Ввод", font=Font(name=S["font"], size=10, color=S["input_ink"]), fill=PatternFill("solid", fgColor=S["input_fill"]),
           border=Border(bottom=thin, left=thin, right=thin, top=thin))
        ns("Итог", font=Font(name=S["font"], size=10, bold=True, color=S["ink"]), border=Border(top=Side(style="medium", color=S["ink"])))
        ns("Примечание", font=Font(name=S["font"], size=9, italic=True, color=S["muted"]), border=Border(), align=Alignment(vertical="top", wrap_text=True))

    def cell(self, ws, r, c, v=None, style="Текст", fmt=None, bold=None, color=None, size=None, align=None, wrap=None):
        x = ws.cell(r, c)
        if v is not None: x.value = v
        x.style = style
        if fmt: x.number_format = FMT.get(fmt, fmt)
        if bold is not None or color or size:
            f = x.font
            x.font = Font(name=f.name, size=size or f.size, bold=f.bold if bold is None else bold, italic=f.italic, color=color or f.color)
        if align or wrap is not None:
            a = x.alignment
            x.alignment = Alignment(horizontal=align or a.horizontal, vertical=a.vertical or "center", wrap_text=a.wrap_text if wrap is None else wrap)
        return x

    # ---------- листы ----------
    def sheet(self, title, heading, subtitle="", widths=None, landscape=True, tab=None):
        """Лист: заголовок-вывод в A1, подпись (единицы, период, источник) в A2, без сетки, печать на ширину."""
        S = self.S
        if self._first:
            ws = self.wb.active; ws.title = title; self._first = False
        else:
            ws = self.wb.create_sheet(title)
        ws.sheet_view.showGridLines = False
        ws.sheet_view.zoomScale = 100
        ws["A1"].value = heading
        ws["A1"].font = Font(name=S["font"], size=15, bold=True, color=S["ink"])
        ws.row_dimensions[1].height = 24
        if subtitle:
            ws["A2"].value = subtitle
            ws["A2"].font = Font(name=S["font"], size=9.5, color=S["muted"])
        for i, w in enumerate(widths or [], 1):
            ws.column_dimensions[L(i)].width = w
        ps = ws.page_setup
        ps.orientation = "landscape" if landscape else "portrait"
        ps.paperSize = ws.PAPERSIZE_A4
        ps.fitToWidth, ps.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_margins.left = ws.page_margins.right = 0.4
        ws.page_margins.top = ws.page_margins.bottom = 0.6
        ws.oddHeader.left.text = self.company
        ws.oddHeader.left.size = 8
        ws.oddFooter.left.text = "&A"
        ws.oddFooter.right.text = "стр. &P из &N"
        ws.oddFooter.left.size = ws.oddFooter.right.size = 8
        ws.print_options.horizontalCentered = True
        if tab: ws.sheet_properties.tabColor = tab
        return ws

    def note(self, ws, r, c, text, span=6, height=None):
        ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + span - 1)
        x = self.cell(ws, r, c, text, "Примечание")
        if height: ws.row_dimensions[r].height = height
        return x

    def table(self, ws, top, left, header, rows, name=None, formats=None, inputs=(), formulas=None, total=None,
              total_label="Итого", widths=None, banded=False, freeze=True, height=None):
        """Таблица с шапкой. rows: значения; formulas: {номер столбца: "=C{r}-B{r}"} — {r} заменяется номером строки.
        inputs: столбцы, которые заполняет человек (стиль «Ввод»). total: {столбец: "sum" | "avg" | "=формула с {a}:{b}"}.
        name: имя «умной» таблицы Excel (фильтр, структурные ссылки). Возвращает (первая строка данных, последняя строка данных)."""
        S = self.S
        formats = formats or [None] * len(header)
        formulas = formulas or {}
        for j, h in enumerate(header):
            self.cell(ws, top, left + j, h, "Шапка")
        ws.row_dimensions[top].height = height or (30 if any(len(str(h)) > 14 for h in header) else 20)
        first = top + 1
        for i, row in enumerate(rows):
            r = first + i
            for j in range(len(header)):
                v = formulas[j].replace("{r}", str(r)) if j in formulas else (row[j] if j < len(row) else None)
                st = "Ввод" if j in inputs else "Текст"
                x = self.cell(ws, r, left + j, v, st, formats[j])
                if banded and i % 2 and st != "Ввод": x.fill = PatternFill("solid", fgColor=S["band"])
                if formats[j] in ("int", "money", "money1", "money2", "pct", "pct1", "num1", "num2", "delta", "dpct", "hours"):
                    x.alignment = Alignment(horizontal="right", vertical="center")
        last = first + len(rows) - 1
        if name:
            ref = f"{L(left)}{top}:{L(left + len(header) - 1)}{last}"
            t = Table(displayName=name, ref=ref)
            t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=False, showColumnStripes=False)
            ws.add_table(t)
        if total:
            tr = last + 1
            self.cell(ws, tr, left, total_label, "Итог")
            for j in range(1, len(header)):
                how = total.get(j)
                col = L(left + j)
                if how == "sum": v = f"=SUM({col}{first}:{col}{last})"
                elif how == "avg": v = f"=AVERAGE({col}{first}:{col}{last})"
                elif how: v = how.replace("{a}", f"{col}{first}").replace("{b}", f"{col}{last}").replace("{t}", str(tr))
                else: v = None
                self.cell(ws, tr, left + j, v, "Итог", formats[j])
                if v: ws.cell(tr, left + j).alignment = Alignment(horizontal="right")
        if freeze and ws.freeze_panes is None:
            ws.freeze_panes = ws.cell(first, left + 1)
            ws.print_title_rows = f"{top}:{top}"
        for j, w in enumerate(widths or []):
            if w: ws.column_dimensions[L(left + j)].width = w
        return first, last

    def kpi(self, ws, r, c, label, formula, fmt="int", span=2, accent=False):
        """Плитка KPI: подпись мелко, значение крупно (формула со ссылкой на расчёт)."""
        S = self.S
        if span > 1:
            ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + span - 1)
            ws.merge_cells(start_row=r + 1, start_column=c, end_row=r + 1, end_column=c + span - 1)
        a = ws.cell(r, c, label); a.font = Font(name=S["font"], size=9, color=S["muted"])
        b = ws.cell(r + 1, c, formula); b.font = Font(name=S["font"], size=20, bold=True, color=S["accent"] if accent else S["ink"])
        b.number_format = FMT.get(fmt, fmt); b.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r + 1].height = 32
        top = Side(style="medium" if accent else "thin", color=S["accent"] if accent else S["line"])
        for j in range(span): ws.cell(r, c + j).border = Border(top=top)

    def param(self, ws, r, c, label, value, name, fmt="int", note=None):
        """Допущение: подпись, синяя ячейка ввода и имя (НДС, Ставка_дисконта) для формул."""
        self.cell(ws, r, c, label)
        x = self.cell(ws, r, c + 1, value, "Ввод", fmt)
        x.alignment = Alignment(horizontal="right")
        self.name(name, ws, f"${L(c + 1)}${r}")
        if note: self.cell(ws, r, c + 2, note, "Примечание")
        return f"{name}"

    def name(self, name, ws, ref):
        dn = DefinedName(name, attr_text=f"'{ws.title}'!{ref}")
        self.wb.defined_names[name] = dn

    # ---------- проверки и форматирование ----------
    def choices(self, ws, rng, values, prompt=None):
        src = values if isinstance(values, str) else '"' + ",".join(values) + '"'
        dv = DataValidation(type="list", formula1=src, allow_blank=True, showDropDown=False)
        if prompt: dv.promptTitle, dv.prompt, dv.showInputMessage = "Выберите", prompt, True
        dv.error, dv.errorTitle, dv.showErrorMessage = "Выберите значение из списка", "Нет в списке", True
        ws.add_data_validation(dv); dv.add(rng)
        return dv

    def numbers_only(self, ws, rng, minimum=0):
        dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1=str(minimum), allow_blank=True)
        dv.error, dv.showErrorMessage = f"Нужно число не меньше {minimum}", True
        ws.add_data_validation(dv); dv.add(rng)

    def bars(self, ws, rng, color=None):
        ws.conditional_formatting.add(rng, DataBarRule(start_type="num", start_value=0, end_type="max", color=color or self.S["accent"], showValue=True))

    def heat(self, ws, rng, reverse=False):
        lo, mid, hi = ("F8696B", "FFEB84", "63BE7B") if not reverse else ("63BE7B", "FFEB84", "F8696B")
        ws.conditional_formatting.add(rng, ColorScaleRule(start_type="min", start_color=lo, mid_type="percentile", mid_value=50, mid_color=mid, end_type="max", end_color=hi))

    def negative_red(self, ws, rng):
        ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000")))

    def status_colors(self, ws, rng, mapping=None):
        """Заливка по тексту статуса: «Готово» зелёным, «В работе» жёлтым, «Просрочено» красным."""
        mapping = mapping or {"Готово": "D7F0DD", "Выполнено": "D7F0DD", "В графике": "D7F0DD", "В работе": "FFF1C2", "Риск": "FFF1C2",
                              "Просрочено": "F9D3D0", "Отставание": "F9D3D0", "Высокий": "F9D3D0", "Средний": "FFF1C2", "Низкий": "D7F0DD"}
        first = rng.split(":")[0]
        for text, col in mapping.items():
            ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{first}="{text}"'], fill=PatternFill("solid", fgColor=col, bgColor=col)))

    def icons(self, ws, rng, kind="3TrafficLights1", values=(0, 0.9, 1)):
        ws.conditional_formatting.add(rng, IconSetRule(kind, "num", list(values), showValue=True))

    def rule(self, ws, rng, formula, fill=None, font_color=None, bold=False):
        ws.conditional_formatting.add(rng, FormulaRule(formula=[formula], fill=PatternFill("solid", fgColor=fill, bgColor=fill) if fill else None,
                                                       font=Font(color=font_color, bold=bold) if (font_color or bold) else None))

    # ---------- графики ----------
    def chart(self, ws, kind, data_ref, cats_ref, anchor, title=None, width=16, height=7.5, colors=None, labels=True, stacked=False, y_title=None, rows=False):
        """Родной график Excel. data_ref: (лист, мин_столбец, мин_строка, макс_столбец, макс_строка) с заголовками рядов в первой строке.
        rows=True: ряды идут строками, первый столбец диапазона — подпись ряда (строка итогов, строка «Денежный поток»)."""
        S = self.S
        sh, c1, r1, c2, r2 = data_ref
        data = Reference(sh, min_col=c1, min_row=r1, max_col=c2, max_row=r2)
        cats = Reference(cats_ref[0], min_col=cats_ref[1], min_row=cats_ref[2], max_col=cats_ref[3], max_row=cats_ref[4])
        if kind in ("bar", "col", "hbar"):
            ch = BarChart(); ch.type = "bar" if kind == "hbar" else "col"; ch.gapWidth = 60
            if stacked: ch.grouping = "stacked"; ch.overlap = 100
        elif kind == "line":
            ch = LineChart()
        elif kind in ("pie", "donut"):
            ch = DoughnutChart(holeSize=55) if kind == "donut" else PieChart()
        ch.add_data(data, titles_from_data=True, from_rows=rows)
        ch.set_categories(cats)
        ch.title = title
        ch.width, ch.height = width, height
        ch.style = 2
        n = (r2 - r1 + 1) if rows else (c2 - c1 + 1)
        greys = ["B7BDC6", "8E96A3", "D5DAE1"]
        palette = colors or ([S["accent"]] if n == 1 else [greys[i % 3] for i in range(n - 1)] + [S["accent"]])
        for i, s in enumerate(ch.series):
            col = palette[i % len(palette)]
            if kind == "line":
                s.graphicalProperties.line.solidFill = col; s.graphicalProperties.line.width = 28000; s.smooth = False
            elif kind not in ("pie", "donut"):
                s.graphicalProperties.solidFill = col; s.graphicalProperties.line.noFill = True
        if labels:
            ch.dataLabels = DataLabelList(); ch.dataLabels.showVal = True
            ch.dataLabels.showSerName = ch.dataLabels.showCatName = ch.dataLabels.showLegendKey = False
            if kind in ("pie", "donut"): ch.dataLabels.showPercent, ch.dataLabels.showVal = True, False
        if kind not in ("pie", "donut"):
            ch.y_axis.majorGridlines = None
            ch.y_axis.delete = labels
            ch.x_axis.delete = False
            ch.x_axis.tickLblPos = "low"
            if kind == "hbar": ch.x_axis.scaling.orientation = "maxMin"
            if y_title: ch.y_axis.title = y_title
            ch.legend = None if n == 1 else ch.legend
            if ch.legend is not None: ch.legend.position = "t"
        ws.add_chart(ch, anchor)
        return ch

    # ---------- служебное ----------
    def readme(self, rows, title="Как пользоваться", first=True):
        """Лист-инструкция первым: что заполнять, что считается само, откуда данные."""
        S = self.S
        ws = self.wb.create_sheet(title, 0 if first else None)
        ws.sheet_view.showGridLines = False
        ws.column_dimensions["A"].width = 26; ws.column_dimensions["B"].width = 90
        ps = ws.page_setup; ps.orientation = "portrait"; ps.paperSize = ws.PAPERSIZE_A4; ps.fitToWidth, ps.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws["A1"].value = title; ws["A1"].font = Font(name=S["font"], size=15, bold=True, color=S["ink"])
        ws["A2"].value = self.company; ws["A2"].font = Font(name=S["font"], size=9.5, color=S["muted"])
        for i, (k, v) in enumerate(rows, 4):
            a = self.cell(ws, i, 1, k, bold=True); b = self.cell(ws, i, 2, v, wrap=True)
            ws.row_dimensions[i].height = 18 if len(v) < 95 else 32
        r = len(rows) + 5
        self.cell(ws, r, 1, "Пример ввода", bold=True); self.cell(ws, r, 2, "Синяя ячейка на светлом фоне", "Ввод")
        self.cell(ws, r + 1, 1, "Пример расчёта", bold=True); self.cell(ws, r + 1, 2, "Чёрный текст: формула, не меняйте")
        self.wb.active = 0
        return ws

    def save(self, path):
        p = self.wb.properties
        p.creator, p.title = self.company, ""
        p.created = p.modified = datetime.datetime(2026, 1, 1)
        self.wb.calculation.fullCalcOnLoad = True          # Excel пересчитает всё при открытии
        self.wb.save(path)
        return path
