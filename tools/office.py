"""Каталоги документов Word (docx/) и таблиц Excel (xlsx/): добавить, пересобрать, проверить.

    python tools/office.py add ФАЙЛ.docx --slug sales-report --group reports --kind "Отчёт о работе" \
        --style "Arial, синий акцент" --take "KPI-строка, план/факт" --source ССЫЛКА --author АВТОР --license MIT
    python tools/office.py add ФАЙЛ.xlsx --slug budget --group finance --kind "Бюджет проекта" ...
    python tools/office.py rebuild docx      # пересчитать метрики, превью, CATALOG.md
    python tools/office.py check             # проверить обе базы

Номера сквозные внутри базы и не переиспользуются: № 7 в docx/ и № 7 в xlsx/ — разные файлы.
Для превью нужны LibreOffice и pip install pillow pymupdf openpyxl python-docx.
"""
import argparse, collections, datetime, hashlib, json, pathlib, re, shutil, subprocess, sys, tempfile, zipfile
import xml.etree.ElementTree as ET

ROOT = pathlib.Path(__file__).resolve().parent.parent
KINDS = {
    "docx": dict(title="Документы Word", noun="документ", ext=(".docx",), groups={
        "reports": "Отчёты и аналитика", "orgadmin": "Распорядительные и служебные", "clients": "Клиентам и партнёрам",
        "contracts": "Договоры, акты, доверенности", "projects": "Проекты, ИТ, процессы", "hr": "Кадры", "pr": "PR и внешние коммуникации"}),
    "xlsx": dict(title="Таблицы Excel", noun="таблица", ext=(".xlsx",), groups={
        "finance": "Финансы и бюджет", "sales": "Продажи и клиенты", "projects": "Проекты и задачи", "ops": "Операции и склад",
        "hr": "Кадры и время", "analysis": "Анализ и решения"}),
}
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def kind_of(path):
    ext = pathlib.Path(path).suffix.lower()
    for k, v in KINDS.items():
        if ext in v["ext"]: return k
    sys.exit(f"Не знаю, куда класть {ext}: нужен .docx или .xlsx")


def base(k):
    return ROOT / k


def load(k):
    f = base(k) / "catalog.json"
    return json.loads(f.read_text("utf8")) if f.exists() else []


# ---------- рендер ----------
def soffice():
    found = shutil.which("soffice") or shutil.which("libreoffice")
    for p in ("C:/Program Files/LibreOffice/program/soffice.exe", "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if not found and pathlib.Path(p).exists(): found = p
    return found


def to_pdf(path, tmp):
    exe = soffice() or sys.exit("LibreOffice не найден: он нужен для превью.")
    subprocess.run([exe, f"-env:UserInstallation={pathlib.Path(tmp, 'profile').as_uri()}", "--headless", "--norestore",
                    "--convert-to", "pdf", "--outdir", str(tmp), str(path)], check=True, capture_output=True, timeout=600)
    pdf = pathlib.Path(tmp, pathlib.Path(path).stem + ".pdf")
    if not pdf.exists(): sys.exit(f"LibreOffice не смог открыть {path}")
    return pdf


def pages(path, width=520, limit=8):
    import pymupdf
    from PIL import Image
    with tempfile.TemporaryDirectory() as tmp:
        with pymupdf.open(to_pdf(path, tmp)) as doc:
            out, n = [], len(doc)
            for page in list(doc)[:limit]:
                z = width / page.rect.width
                px = page.get_pixmap(matrix=pymupdf.Matrix(z, z), alpha=False)
                out.append(Image.frombytes("RGB", (px.width, px.height), px.samples))
            return out, n


def make_preview(images, path):
    """Страницы в ряд (до 4 в строке) на сером фоне, высота клетки по самой высокой странице."""
    from PIL import Image
    cols = min(4, len(images))
    w = 360
    scaled = [im.resize((w, round(im.height * w / im.width)), Image.LANCZOS) for im in images]
    h = max(im.height for im in scaled)
    g = 10
    rows = -(-len(scaled) // cols)
    sheet = Image.new("RGB", (cols * (w + g) + g, rows * (h + g) + g), (205, 209, 215))
    for i, im in enumerate(scaled):
        sheet.paste(im, (g + i % cols * (w + g), g + i // cols * (h + g)))
    sheet.save(path, quality=80)


# ---------- метрики ----------
def measure_docx(path, n_pages):
    import docx
    d = docx.Document(path)
    z = zipfile.ZipFile(path)
    body = z.read("word/document.xml").decode("utf8")
    st = d.styles
    sec = d.sections[0]
    mm = lambda e: round(e / 36000) if e is not None else None
    heads = collections.Counter(p.style.name for p in d.paragraphs if p.style.name.startswith("Heading"))
    words = sum(len(p.text.split()) for p in d.paragraphs) + sum(len(c.text.split()) for t in d.tables for r in t.rows for c in r.cells)
    font = lambda name: (st[name].font.name if name in [s.name for s in st] else None)
    return {
        "pages": n_pages,
        "words": words,
        "paper": "A4" if abs((sec.page_width or 0) - 7560310) < 40000 or abs((sec.page_height or 0) - 7560310) < 40000 else f"{mm(sec.page_width)}×{mm(sec.page_height)} мм",
        "orientation": "альбомная" if (sec.page_width or 0) > (sec.page_height or 0) else "книжная",
        "margins_mm": [mm(sec.top_margin), mm(sec.right_margin), mm(sec.bottom_margin), mm(sec.left_margin)],
        "fonts": list(dict.fromkeys(f for f in (font("Heading 1"), font("Normal")) if f)),
        "body_pt": st["Normal"].font.size.pt if st["Normal"].font.size else None,
        "headings": sum(heads.values()),
        "tables": len(d.tables),
        "images": sum(1 for f in z.namelist() if f.startswith("word/media/")),
        "toc": " TOC " in body or "TOC \\" in body,
        "page_numbers": any(b" PAGE " in z.read(f) for f in z.namelist() if re.fullmatch(r"word/footer\d*\.xml", f)) or " PAGE " in body,
        "captions": body.count(" SEQ "),
    }


def measure_xlsx(path, n_pages):
    import openpyxl
    wb = openpyxl.load_workbook(path)
    sheets, formulas, tables, charts, cf, dv, freeze = [], 0, 0, 0, 0, 0, 0
    for ws in wb.worksheets:
        sheets.append(ws.title)
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="): formulas += 1
        tables += len(ws.tables)
        charts += len(ws._charts)
        cf += len(ws.conditional_formatting)
        dv += len(ws.data_validations.dataValidation) if ws.data_validations else 0
        freeze += ws.freeze_panes is not None
    return {"sheets": sheets, "formulas": formulas, "tables": tables, "charts": charts, "conditional_formats": cf,
            "validations": dv, "named_ranges": len(wb.defined_names), "frozen_sheets": freeze, "print_pages": n_pages}


def formula_errors(path):
    """Пересчёт в LibreOffice и поиск ошибок #REF!, #DIV/0!, #NAME?, #VALUE!, #N/A в значениях."""
    import openpyxl
    exe = soffice()
    if not exe: return ["LibreOffice не найден: формулы не проверены"]
    with tempfile.TemporaryDirectory() as tmp:
        out = pathlib.Path(tmp, "calc"); out.mkdir()
        subprocess.run([exe, f"-env:UserInstallation={pathlib.Path(tmp, 'profile').as_uri()}", "--headless", "--norestore",
                        "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out), str(path)], check=True, capture_output=True, timeout=600)
        wb = openpyxl.load_workbook(out / pathlib.Path(path).name, data_only=True)
        bad = []
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and re.fullmatch(r"#(REF!|DIV/0!|NAME\?|VALUE!|N/A|NUM!|NULL!)", c.value):
                        bad.append(f"{ws.title}!{c.coordinate}: {c.value}")
        return bad


# ---------- каталог ----------
def save(k, items):
    K = KINDS[k]
    items.sort(key=lambda d: d["n"])
    (base(k) / "catalog.json").write_text(json.dumps(items, ensure_ascii=False, indent=1) + "\n", "utf8")
    cell = lambda s: str(s).replace("|", "/").replace("\n", " ")
    out = [f"# {K['title']}: каталог", "",
           f"Всего: {len(items)}. Файл собирает `tools/office.py`, руками не править. Метрики, шрифты, поля и лицензии лежат в `catalog.json`.", "",
           f"Файл № 7 лежит в `{k}/files/007-….{k}`, ссылка открывает превью страниц. Как работать с базой: [`GUIDE.md`](GUIDE.md)."]
    for g, title in K["groups"].items():
        rows = [d for d in items if d["group"] == g]
        if not rows: continue
        if k == "docx":
            out += ["", f"## {title}", "", "| № | Документ | Вид | Стиль | Что взять | Стр. | Лицензия |", "|--:|---|---|---|---|---|---|"]
            out += [f"| {d['n']} | [{d['slug']}]({pathlib.Path(d['preview']).relative_to(k)}) | {cell(d['kind'])} | {cell(d['style'])} | {cell(d['take'])} | {d['pages']} | {d['source']['license']} |" for d in rows]
        else:
            out += ["", f"## {title}", "", "| № | Таблица | Вид | Стиль | Что взять | Листы | Формул | Лицензия |", "|--:|---|---|---|---|---|---|---|"]
            out += [f"| {d['n']} | [{d['slug']}]({pathlib.Path(d['preview']).relative_to(k)}) | {cell(d['kind'])} | {cell(d['style'])} | {cell(d['take'])} | {len(d['sheets'])} | {d['formulas']} | {d['source']['license']} |" for d in rows]
    (base(k) / "CATALOG.md").write_text("\n".join(out) + "\n", "utf8")
    # указатель «какой документ нужен → номер»
    by = collections.defaultdict(list)
    for d in items: by[d["kind"]].append(d["n"])
    idx = [f"# Какой {K['noun']} нужен → номер", "", "| Вид | Номера |", "|---|---|"] + [f"| {kd} | {', '.join(map(str, ns))} |" for kd, ns in sorted(by.items())]
    (base(k) / "TYPES.md").write_text("\n".join(idx) + "\n", "utf8")


def add(a):
    src = pathlib.Path(a.file)
    k = kind_of(src)
    if not zipfile.is_zipfile(src): sys.exit(f"Нет такого файла или он повреждён: {src}")
    with zipfile.ZipFile(src) as z:
        names = z.namelist()
        if z.testzip(): sys.exit("Архив повреждён")
        if any("vbaProject" in n or "/activeX/" in n for n in names): sys.exit("В файле макросы или ActiveX: такой в базу не берём")
    if not re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", a.slug): sys.exit("slug: латиница, цифры и дефисы")
    if a.group not in KINDS[k]["groups"]: sys.exit(f"--group для {k}: {', '.join(KINDS[k]['groups'])}")
    if src.stat().st_size > 50e6: sys.exit("Больше 50 МБ")
    items = load(k)
    digest = hashlib.sha256(src.read_bytes()).hexdigest()
    for d in items:
        if d["slug"] == a.slug: sys.exit(f"slug уже занят: № {d['n']}")
        if hashlib.sha256((ROOT / d["file"]).read_bytes()).hexdigest() == digest: sys.exit(f"Такой файл уже есть: № {d['n']}")
    if k == "xlsx":
        bad = formula_errors(src)
        if bad: sys.exit("Ошибки в формулах после пересчёта:\n" + "\n".join(bad[:20]))
    n = max([d["n"] for d in items] + [load_max(k)], default=0) + 1
    name = f"{n:03d}-{a.slug}"
    for sub in ("files", "previews"): (base(k) / sub).mkdir(parents=True, exist_ok=True)
    dst = base(k) / "files" / f"{name}{src.suffix.lower()}"
    shutil.copyfile(src, dst)
    imgs, total = pages(dst)
    make_preview(imgs, base(k) / "previews" / f"{name}.jpg")
    metrics = measure_docx(dst, total) if k == "docx" else measure_xlsx(dst, total)
    items.append({"n": n, "slug": a.slug, "file": f"{k}/files/{name}{src.suffix.lower()}", "preview": f"{k}/previews/{name}.jpg", "group": a.group,
                  "kind": a.kind, "style": a.style, "take": a.take, "lang": a.lang, **metrics,
                  "source": {"author": a.author, "url": a.source, "license": a.license}, "added": datetime.date.today().isoformat()})
    save(k, items)
    (base(k) / ".maxn").write_text(str(n))
    print(f"Добавлено: {k} № {n} {a.slug}. Посмотри {k}/previews/{name}.jpg")


def load_max(k):
    f = base(k) / ".maxn"
    return int(f.read_text()) if f.exists() else 0


def rebuild(a):
    for k in ([a.kind] if a.kind else KINDS):
        items = load(k)
        for d in items:
            f = ROOT / d["file"]
            imgs, total = pages(f)
            make_preview(imgs, ROOT / d["preview"])
            d.update(measure_docx(f, total) if k == "docx" else measure_xlsx(f, total))
        save(k, items)
        print(f"{k}: пересобрано {len(items)}")


def check(a):
    bad = []
    for k in KINDS:
        items = load(k)
        for field in ("n", "slug", "file"):
            bad += [f"{k}: повтор {field}: {v}" for v, c in collections.Counter(d[field] for d in items).items() if c > 1]
        for d in items:
            f = ROOT / d["file"]
            if d["group"] not in KINDS[k]["groups"]: bad.append(f"{k} № {d['n']}: нет группы {d['group']}")
            if not (ROOT / d["preview"]).exists(): bad.append(f"{k} № {d['n']}: нет превью")
            if not f.exists(): bad.append(f"{k} № {d['n']}: нет файла"); continue
            with zipfile.ZipFile(f) as z:
                if z.testzip(): bad.append(f"{k} № {d['n']}: архив повреждён")
            if k == "xlsx" and a.formulas:
                bad += [f"xlsx № {d['n']}: {e}" for e in formula_errors(f)]
        folder = base(k) / "files"
        if folder.exists():
            extra = {p.name for p in folder.iterdir()} - {pathlib.Path(d["file"]).name for d in items}
            bad += [f"{k}: файла нет в каталоге: {x}" for x in sorted(extra)]
    print("\n".join(bad) if bad else "Всё в порядке: " + ", ".join(f"{k} {len(load(k))}" for k in KINDS))
    sys.exit(bool(bad))


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(required=True)
    p = sub.add_parser("add")
    p.add_argument("file")
    for opt in ("slug", "group", "kind", "style", "take", "source", "author", "license"): p.add_argument("--" + opt, required=True)
    p.add_argument("--lang", default="ru")
    p.set_defaults(run=add)
    p = sub.add_parser("rebuild"); p.add_argument("kind", nargs="?", choices=KINDS); p.set_defaults(run=rebuild)
    p = sub.add_parser("check"); p.add_argument("--formulas", action="store_true", help="пересчитать формулы xlsx в LibreOffice (дольше)"); p.set_defaults(run=check)
    if hasattr(sys.stdout, "reconfigure"): sys.stdout.reconfigure(encoding="utf-8")
    args = ap.parse_args()
    args.run(args)
