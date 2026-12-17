"""Управление базой презентаций.

    python tools/library.py add ФАЙЛ.pptx --slug network-audit --category corporate \
        --style "Белое поле, один зелёный акцент" --take "Схема сети, карточки рисков, план работ" \
        --source https://github.com/автор/репозиторий --author автор --license MIT
    python tools/library.py mark 101.7 101.9 --type "Водопад"     # занести слайды в указатель SLIDES.md
    python tools/library.py mark 101.4 --type "Схема сети" --group schemes     # новый тип слайда
    python tools/library.py remove 37      # убрать презентацию; номера остальных не меняются
    python tools/library.py rebuild        # пересчитать метрики, CATALOG.md, SLIDES.md, SOURCES.md и картинки
    python tools/library.py check          # проверить, что всё на месте и файлы целые

Руками в catalog.json правятся только slug, category, style, take, lang, source: остальное считает скрипт.
Для превью нужны LibreOffice и: pip install pillow pymupdf
"""
import argparse, collections, datetime, hashlib, json, pathlib, re, shutil, subprocess, sys, tempfile, zipfile
import xml.etree.ElementTree as ET

ROOT = pathlib.Path(__file__).resolve().parent.parent
CATALOG = ROOT / "catalog.json"
TYPES = ROOT / "slide-types.json"
CATEGORIES = {
    "corporate": "Корпоративные и консалтинг",
    "light": "Светлые для внешних показов: клиентам, партнёрам, кандидатам",
    "companies": "Доклады технологических компаний",
    "motion": "Анимация и Morph",
    "tech-dark": "Технологичные и тёмные",
    "editorial": "Редакционные и премиум",
    "creative": "Яркие и смелые",
    "libraries": "Библиотеки схем, макетов и иконок",
}
LANGS = {"ru": "русский", "en": "английский", "ko": "корейский", "zh": "китайский", "ja": "японский",
         "es": "испанский", "fr": "французский", "uz": "узбекский", "de": "немецкий", "": "без текста"}
GROUPS = {
    "frame": "Каркас",
    "compare": "Сравнение и выбор",
    "charts": "Графики и таблицы",
    "plan": "План и люди",
    "schemes": "Процессы и схемы",
    "market": "Рынок и клиент",
    "morph": "Приёмы morph: слайд «до» и слайд «после»",
}
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
CELL, GAP = (400, 225), 8                      # клетка превью


# ---------- метрики из XML ----------

def local(tag):
    return tag.rsplit("}", 1)[-1]


def motion_keys():
    """Соответствие «XML из файла → ключ в animations/library.json»."""
    tr, fx = {}, {}
    for e in json.loads((ROOT / "animations/library.json").read_text("utf8")):
        if e["kind"] == "transition":
            m = re.match(r"<\w+:(\w+)", e["xml"])
            prst = re.search(r'prst="(\w+)"', e["xml"])
            tr.setdefault(prst[1] if prst else m[1], e["key"])
        elif e["kind"] == "effect":
            fx.setdefault((e["preset"][0], e["preset"][1]), e["key"])
    for k, v in {"exit 1": "disappear", "exit 4": "shape_out", "exit 9": "dissolve_out", "entr 3": "blinds_in", "entr 4": "shape_in",
                 "entr 47": "float_in", "emph 7": "line_color", "emph 24": "darken", "emph 30": "lighten", "emph 37": "turntable_3d"}.items():
        fx.setdefault((k.split()[0], int(k.split()[1])), v)
    tr.update(diamond="shape", plus="shape", circle="shape", wedge="clock", wheelReverse="clock", pull="uncover")
    return tr, fx


def transition_of(slide, names):
    """Настоящий переход слайда: ветка Choice важнее запасной Fallback."""
    for child in slide:
        node = child
        if child.tag == MC + "AlternateContent":
            choice = child.find(MC + "Choice")
            node = choice.find(P + "transition") if choice is not None else None
        if node is not None and node.tag == P + "transition":
            for x in node:
                if local(x.tag) not in ("sndAc", "extLst"):
                    key = x.get("prst") or local(x.tag)
                    return names.get(key, key)
    return None


def language(text):
    n = collections.Counter()
    for ch in text:
        o = ord(ch)
        if 0xAC00 <= o <= 0xD7AF: n["ko"] += 1
        elif 0x3040 <= o <= 0x30FF: n["ja"] += 3         # кана встречается только в японском
        elif 0x4E00 <= o <= 0x9FFF: n["zh"] += 1
        elif 0x400 <= o <= 0x4FF: n["ru"] += .5
        elif ch.isalpha() and o < 0x250: n["en"] += .25
    if not n: return ""
    if n["ja"] and n["zh"] and n["ja"] > n["zh"] * .3: return "ja"
    return n.most_common(1)[0][0]


def measure(path):
    """Считает всё, что можно узнать из файла без PowerPoint."""
    trans_names, fx_names = motion_keys()
    z = zipfile.ZipFile(path)
    files = z.namelist()
    num = lambda s: int(re.findall(r"\d+", s)[-1])
    slides = sorted((f for f in files if re.fullmatch(r"ppt/slides/slide\d+\.xml", f)), key=num)
    pres = ET.fromstring(z.read("ppt/presentation.xml"))
    size = pres.find(P + "sldSz")
    ratio = int(size.get("cx")) / int(size.get("cy"))
    theme, scheme, major, minor = None, {}, "", ""
    for f in sorted((f for f in files if re.fullmatch(r"ppt/theme/theme\d+\.xml", f)), key=num)[:1]:
        theme = ET.fromstring(z.read(f))
        for c in theme.find(f".//{A}clrScheme"):
            scheme[local(c.tag)] = (c[0].get("lastClr") or c[0].get("val") or "").upper()
        major = theme.find(f".//{A}majorFont/{A}latin").get("typeface") or ""
        minor = theme.find(f".//{A}minorFont/{A}latin").get("typeface") or ""
    scheme.update(bg1=scheme.get("lt1", ""), tx1=scheme.get("dk1", ""), bg2=scheme.get("lt2", ""), tx2=scheme.get("dk2", ""))
    fonts, colors, trans, fx = (collections.Counter() for _ in range(4))
    tables = animated = models = 0
    text = []
    for f in slides:
        root = ET.fromstring(z.read(f))
        t = transition_of(root, trans_names)
        if t: trans[t] += 1
        moves = [x for x in root.iter(P + "cTn") if x.get("presetID") and x.get("presetClass") in ("entr", "emph", "exit", "path")]
        animated += bool(moves)
        for x in moves:
            cls, pid = x.get("presetClass"), int(x.get("presetID"))
            fx[fx_names.get((cls, pid), "path_custom" if cls == "path" else f"{cls}:{pid}")] += 1
        for x in root.iter():
            tag = local(x.tag) if isinstance(x.tag, str) else ""
            if tag == "latin" and not x.get("typeface", "+").startswith("+"): fonts[x.get("typeface")] += 1
            elif tag == "srgbClr": colors[x.get("val").upper()] += 1
            elif tag == "schemeClr" and scheme.get(x.get("val")): colors[scheme[x.get("val")]] += 1
            elif tag == "tbl": tables += 1
            elif tag == "model3d": models += 1
            elif x.tag == A + "t" and x.text: text.append(x.text)
    used = [f for f, _ in fonts.most_common(4)]
    media = [f.lower() for f in files if f.startswith("ppt/media/")]
    return {
        "slides": len(slides),
        "ratio": {1.78: "16:9", 1.33: "4:3", 1.6: "16:10"}.get(round(ratio, 2), f"{ratio:.2f}:1"),
        "size_mb": round(pathlib.Path(path).stat().st_size / 1e6, 2),
        "animated_slides": animated,
        "transition_slides": sum(trans.values()),
        "transitions": [k for k, _ in trans.most_common()],
        "effects": [k for k, _ in fx.most_common(12)],
        "charts": sum(bool(re.fullmatch(r"ppt/charts/chart(Ex)?\d+\.xml", f)) for f in files),
        "tables": tables,
        "videos": sum(f.endswith((".mp4", ".mov", ".wmv", ".avi", ".m4v", ".webm")) for f in media),
        "models_3d": models and len({f for f in media if f.endswith(".glb")}) or 0,
        "fonts": used or list(dict.fromkeys(f for f in (major, minor) if f)),
        "palette": ["#" + c for c, _ in colors.most_common(6)],
    }, language(" ".join(text))


# ---------- превью ----------

def soffice():
    found = shutil.which("soffice") or shutil.which("libreoffice")
    for p in ("C:/Program Files/LibreOffice/program/soffice.exe", "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if not found and pathlib.Path(p).exists(): found = p
    return found


def render(path, width=800):
    """Все слайды презентации картинками PIL: LibreOffice → PDF → растр. Анимация на них не видна."""
    import pymupdf
    from PIL import Image
    exe = soffice()
    if not exe: sys.exit("LibreOffice не найден. Поставь его (Windows: winget install TheDocumentFoundation.LibreOffice) и повтори.")
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([exe, f"-env:UserInstallation={pathlib.Path(tmp, 'profile').as_uri()}", "--headless", "--norestore",
                        "--convert-to", "pdf", "--outdir", tmp, str(path)], check=True, capture_output=True, timeout=600)
        pdf = pathlib.Path(tmp, pathlib.Path(path).stem + ".pdf")
        if not pdf.exists(): sys.exit(f"LibreOffice не смог открыть {path}")
        with pymupdf.open(pdf) as doc:
            out = []
            for page in doc:
                px = page.get_pixmap(matrix=pymupdf.Matrix(width / page.rect.width, width / page.rect.width), alpha=False)
                out.append(Image.frombytes("RGB", (px.width, px.height), px.samples))
            return out


def make_preview(slides, path):
    """Сетка до 12 непохожих слайдов."""
    from PIL import Image, ImageChops, ImageStat
    small = [s.resize((64, 36)) for s in slides]
    full = [i for i, s in enumerate(small) if sum(ImageStat.Stat(s.convert("L")).stddev) > 9] or list(range(len(slides)))
    if len(full) > 12:
        differs = lambda i, chosen: all(sum(ImageStat.Stat(ImageChops.difference(small[i], small[j])).mean) > 14 for j in chosen)
        chosen = []
        for k in range(12):
            c = round(k * (len(full) - 1) / 11)
            near = [full[c + d] for d in (0, 1, -1, 2, -2, 3, -3) if 0 <= c + d < len(full)]
            chosen += [i for i in near if i not in chosen and differs(i, chosen)][:1]
        chosen += [i for i in full if i not in chosen][:12 - len(chosen)]
        full = sorted(chosen)
    cols = 4 if len(full) > 4 else min(2, len(full))
    rows = -(-len(full) // cols)
    (w, h), g = CELL, GAP
    grid = Image.new("RGB", (cols * (w + g) + g, rows * (h + g) + g), (205, 209, 215))
    for k, i in enumerate(full):
        grid.paste(slides[i].resize((w, h), Image.LANCZOS), (g + k % cols * (w + g), g + k // cols * (h + g)))
    grid.save(path, quality=78)


def make_overview(decks):
    """Все обложки с номерами на одной картинке, по категориям."""
    from PIL import Image, ImageDraw, ImageFont
    w, h, g, cols, head = 240, 135, 10, 10, 54
    bold = ImageFont.truetype(str(ROOT / "fonts/Onest/Onest-700Bold.ttf"), 24)
    digits = ImageFont.truetype(str(ROOT / "fonts/Onest/Onest-700Bold.ttf"), 20)
    groups = [(t, [d for d in decks if d["category"] == c]) for c, t in CATEGORIES.items()]
    groups = [x for x in groups if x[1]]
    height = sum(head + -(-len(ds) // cols) * (h + g) for _, ds in groups) + 2 * g
    im = Image.new("RGB", (cols * (w + g) + g, height), (22, 25, 31))
    draw, y = ImageDraw.Draw(im), g
    for title, ds in groups:
        draw.text((g, y + 12), title, font=bold, fill=(240, 243, 248))
        y += head
        for k, d in enumerate(ds):
            x0, y0 = g + k % cols * (w + g), y + k // cols * (h + g)
            if (ROOT / d["preview"]).exists():
                with Image.open(ROOT / d["preview"]) as p:
                    im.paste(p.convert("RGB").crop((GAP, GAP, GAP + CELL[0], GAP + CELL[1])).resize((w, h), Image.LANCZOS), (x0, y0))
            label = str(d["n"])
            tw = draw.textlength(label, font=digits)
            draw.rounded_rectangle((x0 + 6, y0 + h - 34, x0 + 22 + tw, y0 + h - 6), 7, fill=(255, 214, 10))
            draw.text((x0 + 14, y0 + h - 33), label, font=digits, fill=(15, 17, 21))
        y += -(-len(ds) // cols) * (h + g)
    im.save(ROOT / "overview.jpg", quality=84)


# ---------- каталог ----------

def load():
    return json.loads(CATALOG.read_text("utf8")) if CATALOG.exists() else []


def save(decks):
    decks.sort(key=lambda d: d["n"])
    CATALOG.write_text(json.dumps(decks, ensure_ascii=False, indent=1) + "\n", "utf8")
    cell = lambda s: str(s).replace("|", "/").replace("\n", " ")
    out = ["# Каталог презентаций", "",
           f"Всего: {len(decks)}. Файл собирает `tools/library.py`, руками не править. "
           "Палитры, шрифты, эффекты и метрики каждой презентации лежат в `catalog.json`, авторы и лицензии в `SOURCES.md`.", "",
           "Файл № 7 лежит в `decks/007-….pptx`, ссылка в таблице открывает его превью. «Слайды» = всего / с анимацией объектов. "
           "Переходы названы ключами из `animations/library.json`."]
    for c, title in CATEGORIES.items():
        rows = [d for d in decks if d["category"] == c]
        if not rows: continue
        out += ["", f"## {title}", "", "| № | Презентация | Стиль | Что взять | Слайды | Переходы | Язык |", "|--:|---|---|---|---|---|---|"]
        for d in rows:
            out.append(f"| {d['n']} | [{d['slug']}]({d['preview']}) | {cell(d['style'])} | {cell(d['take'])} | "
                       f"{d['slides']} / {d['animated_slides']} | {', '.join(d['transitions'][:5]) or '–'} | {d['lang'] or '–'} |")
    (ROOT / "CATALOG.md").write_text("\n".join(out) + "\n", "utf8")
    src = ["# Источники и лицензии", "",
           "Презентации принадлежат авторам и лежат здесь на условиях их открытых лицензий. Файлы не изменены, если в примечании не сказано иное.",
           "Логотипы, товарные знаки, фотографии людей и тексты компаний лицензия на файл не передаёт: их в свои презентации не переносить.", "",
           "| № | Презентация | Автор | Лицензия | Откуда | Примечание |", "|--:|---|---|---|---|---|"]
    for d in decks:
        s = d["source"]
        src.append(f"| {d['n']} | {d['slug']} | {cell(s['author'])} | {s['license']} | [ссылка]({s['url']}) | {cell(s.get('note', ''))} |")
    src += ["", "## Другие источники", "",
            "| Что | Откуда | Лицензия |", "|---|---|---|",
            "| Определения пресетов анимации PowerPoint в `animations/library.json` (эффекты появления, выделения, исчезновения, пути и их варианты) | "
            "LibreOffice, [`sd/xml/effects.xml`](https://github.com/LibreOffice/core/blob/5c3c8f767b3732033b51a3f6bf620b36e2c42cb3/sd/xml/effects.xml); "
            "перенос и нормализация XML: `tools/refs/import_lo_presets.py`. Эти части файла распространяются на условиях MPL-2.0, "
            "текст лицензии: [mozilla.org/MPL/2.0](https://mozilla.org/MPL/2.0/) | MPL-2.0 |",
            "| Шрифты в `fonts/` | текст лицензии в папке каждого шрифта, список в `fonts/README.md` | SIL OFL 1.1 |"]
    (ROOT / "SOURCES.md").write_text("\n".join(src) + "\n", "utf8")
    make_overview(decks)


# ---------- указатель слайдов по типам ----------

def thumb(ref):
    """«2.9» = презентация 2, слайд 9."""
    n, k = map(int, ref.split("."))
    return ROOT / f"previews/slides/{n:03d}-{k:02d}.jpg"


def load_types():
    return json.loads(TYPES.read_text("utf8")) if TYPES.exists() else []


def save_types(types):
    types = [t for t in types if t["refs"]]
    TYPES.write_text("[\n" + ",\n".join(" " + json.dumps(t, ensure_ascii=False) for t in types) + "\n]\n", "utf8")
    out = ["# Какой слайд нужен → где посмотреть", "",
           "«2.9» = презентация 2, слайд 9: файл `decks/002-….pptx`, картинка `previews/slides/002-09.jpg`. "
           "Картинка группы показывает все её примеры сразу. Файл собирает `tools/library.py` из `slide-types.json`."]
    folder = ROOT / "previews/types"
    folder.mkdir(parents=True, exist_ok=True)
    for old in folder.glob("*.jpg"): old.unlink()
    for g, title in GROUPS.items():
        rows = [t for t in types if t["group"] == g]
        if not rows: continue
        names = [f"previews/types/{g}-{i}.jpg" for i, im in enumerate(type_sheets(rows), 1) if not im.save(ROOT / f"previews/types/{g}-{i}.jpg", quality=84)]
        out += ["", f"## {title}", "", "Все примеры картинкой: " + ", ".join(f"[{n}]({n})" for n in names), "", "| Тип слайда | Примеры |", "|---|---|"]
        out += [f"| {t['type']} | {', '.join(t['refs'])} |" for t in rows]
    (ROOT / "SLIDES.md").write_text("\n".join(out) + "\n", "utf8")


def type_sheets(types, w=220, h=124, cols=7, head=30, limit=1560):
    """Примеры по типам: блоки идут подряд, подпись над первым слайдом блока, высокий лист делится на страницы."""
    from PIL import Image, ImageDraw, ImageFont
    font = ImageFont.truetype(str(ROOT / "fonts/Onest/Onest-700Bold.ttf"), 17)
    small = ImageFont.truetype(str(ROOT / "fonts/Onest/Onest-700Bold.ttf"), 14)
    lines, free = [], 0                                      # строка = [(колонка, подпись, [слайды])]
    for t in types:
        need = max(min(len(t["refs"]), cols), -(-int(font.getlength(t["type"]) + 14) // w))
        for i in range(0, len(t["refs"]), cols):
            part, label = t["refs"][i:i + cols], "…" if i else t["type"]
            width = len(part) if i else need
            if not lines or free < width: lines.append([]); free = cols
            lines[-1].append((cols - free, label, part))
            free -= width
    pages = -(-len(lines) * (h + head) // limit)
    per = -(-len(lines) // pages)
    for start in range(0, len(lines), per):
        page = lines[start:start + per]
        im = Image.new("RGB", (cols * w, len(page) * (h + head)), (22, 25, 31))
        draw = ImageDraw.Draw(im)
        for y, line in enumerate(page):
            y0 = y * (h + head) + head
            for col, label, refs in line:
                draw.text((col * w + 2, y0 - 25), label, font=font, fill=(240, 243, 248))
                for k, ref in enumerate(refs):
                    x0 = (col + k) * w
                    if thumb(ref).exists():
                        with Image.open(thumb(ref)) as p: im.paste(p.resize((w - 4, h - 4), Image.LANCZOS), (x0, y0))
                    draw.rectangle((x0, y0, x0 + small.getlength(ref) + 8, y0 + 18), fill=(255, 214, 10))
                    draw.text((x0 + 4, y0), ref, font=small, fill=(15, 17, 21))
        yield im


def mark(a):
    decks, types = {d["n"]: d for d in load()}, load_types()
    entry = next((t for t in types if t["type"].lower() == a.type.lower()), None)
    if not entry:
        if not a.group: sys.exit(f"Типа «{a.type}» ещё нет: укажи --group ({', '.join(GROUPS)}) или возьми имя из SLIDES.md")
        entry = {"group": a.group, "type": a.type, "refs": []}
        types.append(entry)
    for n in sorted({int(r.split(".")[0]) for r in a.refs}):
        if n not in decks: sys.exit(f"№ {n} нет в каталоге")
        need = [r for r in a.refs if int(r.split(".")[0]) == n and not thumb(r).exists()]
        slides = render(ROOT / decks[n]["file"], 640) if need else []
        for r in need:
            k = int(r.split(".")[1])
            if not 1 <= k <= len(slides): sys.exit(f"Слайда {r} нет: в презентации {len(slides)}")
            thumb(r).parent.mkdir(parents=True, exist_ok=True)
            slides[k - 1].save(thumb(r), quality=80)
    entry["refs"] += [r for r in a.refs if r not in entry["refs"]]
    save_types(types)
    print(f"«{entry['type']}»: {', '.join(entry['refs'])}")


# ---------- команды ----------

def add(a):
    src = pathlib.Path(a.file)
    if not zipfile.is_zipfile(src): sys.exit(f"Нет такого файла или это не .pptx: {src}")
    with zipfile.ZipFile(src) as z:
        names = z.namelist()
        if z.testzip() or "ppt/presentation.xml" not in names: sys.exit("Файл повреждён или это не .pptx")
        if any("vbaProject" in n or "/activeX/" in n for n in names): sys.exit("В файле макросы или ActiveX: такой в базу не берём")
    if src.suffix.lower() != ".pptx": sys.exit("Нужен .pptx: открой файл в PowerPoint и сохрани в этом формате")
    if not re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", a.slug): sys.exit("slug: латиница, цифры и дефисы, например network-audit")
    if src.stat().st_size > 50e6: sys.exit("Больше 50 МБ: сожми картинки в PowerPoint (GitHub не любит такие файлы)")
    decks = load()
    digest = hashlib.sha256(src.read_bytes()).hexdigest()
    for d in decks:
        if d["slug"] == a.slug: sys.exit(f"slug уже занят: № {d['n']}")
        if hashlib.sha256((ROOT / d["file"]).read_bytes()).hexdigest() == digest: sys.exit(f"Такой файл уже есть: № {d['n']} {d['slug']}")
    slides = render(src)
    n = max((d["n"] for d in decks), default=0) + 1
    name = f"{n:03d}-{a.slug}"
    shutil.copyfile(src, ROOT / f"decks/{name}.pptx")
    make_preview(slides, ROOT / f"previews/{name}.jpg")
    metrics, lang = measure(src)
    decks.append({"n": n, "slug": a.slug, "file": f"decks/{name}.pptx", "preview": f"previews/{name}.jpg", "category": a.category,
                  "style": a.style, "take": a.take, "lang": a.lang or lang, **metrics,
                  "source": {"author": a.author, "url": a.source, "license": a.license}, "added": datetime.date.today().isoformat()})
    save(decks)
    print(f"Добавлено: № {n}, {metrics['slides']} слайдов. Посмотри previews/{name}.jpg, "
          f"занеси удачные слайды в указатель (mark {n}.СЛАЙД --type …) и закоммить изменения.")


def remove(a):
    decks = load()
    gone = [d for d in decks if d["n"] == a.n] or sys.exit(f"№ {a.n} нет в каталоге")
    for d in gone:
        for f in (d["file"], d["preview"]): (ROOT / f).unlink(missing_ok=True)
    save([d for d in decks if d["n"] != a.n])
    types = load_types()
    for t in types:
        for r in [r for r in t["refs"] if int(r.split(".")[0]) == a.n]:
            thumb(r).unlink(missing_ok=True)
            t["refs"].remove(r)
    save_types(types)
    print(f"Убрано: № {a.n} {gone[0]['slug']}")


def rebuild(a):
    decks = load()
    for d in decks:
        d.update(measure(ROOT / d["file"])[0])
        if not (ROOT / d["preview"]).exists():
            make_preview(render(ROOT / d["file"]), ROOT / d["preview"])
    save(decks)
    save_types(load_types())
    print(f"Пересобрано: {len(decks)}")


def check(a):
    decks, bad = load(), []
    for field in ("n", "slug", "file"):
        bad += [f"повтор {field}: {v}" for v, c in collections.Counter(d[field] for d in decks).items() if c > 1]
    for d in decks:
        f = ROOT / d["file"]
        if d["category"] not in CATEGORIES: bad.append(f"№ {d['n']}: нет категории {d['category']}")
        if not (ROOT / d["preview"]).exists(): bad.append(f"№ {d['n']}: нет превью")
        if not f.exists():
            bad.append(f"№ {d['n']}: нет файла {d['file']}")
            continue
        with zipfile.ZipFile(f) as z:
            if z.testzip(): bad.append(f"№ {d['n']}: архив повреждён")
        if measure(f)[0]["slides"] != d["slides"]: bad.append(f"№ {d['n']}: метрики устарели, нужен rebuild")
    known = {d["n"]: d["slides"] for d in decks}
    for t in load_types():
        if t["group"] not in GROUPS: bad.append(f"«{t['type']}»: нет группы {t['group']}")
        for r in t["refs"]:
            n, k = map(int, r.split("."))
            if k > known.get(n, 0): bad.append(f"«{t['type']}»: слайда {r} нет")
            elif not thumb(r).exists(): bad.append(f"«{t['type']}»: нет картинки {r}")
    extra = {p.name for p in (ROOT / "decks").iterdir()} - {pathlib.Path(d["file"]).name for d in decks}
    bad += [f"файла нет в каталоге: {x}" for x in sorted(extra)]
    print("\n".join(bad) if bad else f"Всё в порядке: {len(decks)} презентаций")
    sys.exit(bool(bad))


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(required=True)
    p = sub.add_parser("add")
    p.add_argument("file")
    for opt in ("slug", "style", "take", "source", "author", "license"): p.add_argument("--" + opt, required=True)
    p.add_argument("--category", required=True, choices=CATEGORIES)
    p.add_argument("--lang", choices=[k for k in LANGS if k])
    p.set_defaults(run=add)
    p = sub.add_parser("mark")
    p.add_argument("refs", nargs="+", metavar="N.СЛАЙД")
    p.add_argument("--type", required=True)
    p.add_argument("--group", choices=GROUPS)
    p.set_defaults(run=mark)
    p = sub.add_parser("remove"); p.add_argument("n", type=int); p.set_defaults(run=remove)
    for name, fn in (("rebuild", rebuild), ("check", check)): sub.add_parser(name).set_defaults(run=fn)
    if hasattr(sys.stdout, "reconfigure"): sys.stdout.reconfigure(encoding="utf-8")
    args = ap.parse_args()
    args.run(args)
