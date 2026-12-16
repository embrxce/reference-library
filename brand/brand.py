"""Фирменный стиль для всех трёх наборов: pptx_kit, docx_kit, xlsx_kit.

    import sys; sys.path.insert(0, "pptx-reference-library/brand")
    import brand
    B = brand.load()                                   # brand/brand.json или свой путь
    deck = Deck(brand.pptx(B), company=B["company"])   # стиль из defaults.pptx_style + цвета и шрифты бренда
    doc  = Doc(brand.docx(B, "warm"), company=B["company"])
    book = Book(brand.xlsx(B), company=B["company"])
    doc.letterhead(B["company"], brand.letterhead_lines(B))

Подставляет только то, что заполнено: пустые поля оставляют стиль эталона.
"""
import json, pathlib, sys
HERE = pathlib.Path(__file__).resolve().parent
ROOT = HERE.parent
for p in (ROOT / "tools" / "refs", ROOT / "docx", ROOT / "xlsx"):
    if str(p) not in sys.path: sys.path.insert(0, str(p))


def load(path=None):
    return json.loads(pathlib.Path(path or HERE / "brand.json").read_text(encoding="utf-8"))


def _c(B, key):
    v = (B.get("colors") or {}).get(key, "")
    return v.lstrip("#").upper() if v else ""


def pptx(B, style=None):
    from pptx_kit import STYLES
    S = dict(STYLES[style or B["defaults"]["pptx_style"]])
    if _c(B, "accent"): S["accent"] = _c(B, "accent")
    f = B.get("fonts") or {}
    if f.get("head"): S["head"] = f["head"]
    if f.get("body"): S["body"] = f["body"]
    return S


def docx(B, style=None):
    from docx_kit import STYLES
    style = style or B["defaults"]["docx_style"]
    S = dict(STYLES[style])
    if _c(B, "accent") and S.get("accent") not in ("000000",): S["accent"] = _c(B, "accent")
    safe = (B.get("fonts") or {}).get("office_safe")
    if safe and style != "gost": S["body"] = S["head"] = safe
    return S


def xlsx(B, style=None):
    from xlsx_kit import STYLES
    S = dict(STYLES[style or B["defaults"]["xlsx_style"]])
    if _c(B, "accent"): S["accent"] = S["head_fill"] = _c(B, "accent")
    safe = (B.get("fonts") or {}).get("office_safe")
    if safe: S["font"] = safe
    return S


def letterhead_lines(B):
    R = B.get("requisites") or {}
    return [x for x in (R.get("address"), " · ".join(v for v in (R.get("phone"), R.get("email"), R.get("site")) if v),
                        f"ИНН {R['inn']}" if R.get("inn") else "") if x]


def bank_lines(B):
    R = B.get("requisites") or {}
    return [R.get("legal_name", B["company"]), f"ИНН {R.get('inn', '[ИНН]')}", R.get("address", "[адрес]"),
            f"р/с {R.get('account', '[счёт]')} в {R.get('bank', '[банк]')}, МФО {R.get('mfo', '[МФО]')}"]
