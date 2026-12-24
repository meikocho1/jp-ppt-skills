"""ページの枠・ロゴ・画像・アイコン。枠とロゴはレイアウト側に置き、PowerPoint で一括して直せるようにする。"""
import copy
import io
import json
from pathlib import Path

from lxml import etree
from PIL import Image, ImageOps, UnidentifiedImageError
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE as S
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches

from base import ACC, BODY, COVER, H, MAIN, MX, PALE, PALE2, SECTION, SUB, TITLE_ONLY, W, WHITE, SpecError, box, put
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
ICONS = json.loads((Path(__file__).resolve().parents[1] / "assets/icons.json").read_text(encoding="utf-8"))
FRAMES = ("rule", "topbar", "pill", "band", "border")
PANEL_X = 9.6                  # 表紙・章扉の右の面
MAX_PX = 2400


# ---------- 画像 ----------
def load_image(cfg, src, where):
    """(データ, 縦横比) を返す。読み直して保存するので、写真に残った撮影場所などの情報は消える。"""
    p = Path(src).expanduser()
    p = p if p.is_absolute() else cfg["dir"] / p
    if not p.is_file():
        raise SpecError(f"{where}: 画像「{src}」が見つかりません。定義ファイルからの相対パスか絶対パスで書いてください")
    if p.suffix.lower() == ".svg":
        raise SpecError(f"{where}: SVG は入れられません。「{p.name}」を PNG（背景は透明、横1000px以上）に書き出してください")
    try:
        im = ImageOps.exif_transpose(Image.open(p))
        im.load()
    except (UnidentifiedImageError, OSError) as e:
        raise SpecError(f"{where}: 「{p.name}」を画像として読めません。PNG か JPEG にしてください（{type(e).__name__}）") from e
    im.thumbnail((MAX_PX, MAX_PX))
    out, alpha = io.BytesIO(), im.mode in ("RGBA", "LA", "P")
    icc = im.info.get("icc_profile") if im.mode in ("RGB", "RGBA") else None   # 色味を保つため、色の定義だけは残す
    im = im.convert("RGBA" if alpha else "RGB")
    im.info = {}      # Pillow は JPEG のコメントなどをここから書き戻す。透明色も入っているので、消すのは convert の後
    im.save(out, icc_profile=icc, **(dict(format="PNG") if alpha else dict(format="JPEG", quality=90)))
    out.seek(0)
    return out, im.width / im.height


def picture(s, cfg, src, x, y, w, h, where, alt="", cover=True, rounded=False, name="画像"):
    """cover=True は枠いっぱいに切り抜き、False は全体を枠内に収める。"""
    data, r = load_image(cfg, src, where)
    if not cover:
        nw, nh = min(w, h * r), min(h, w / r)
        x, y, w, h = x + (w - nw) / 2, y + (h - nh) / 2, nw, nh
    pic = s.shapes.add_picture(data, Inches(x), Inches(y), Inches(w), Inches(h))
    if cover:
        k = w / h
        if r > k:
            pic.crop_left = pic.crop_right = (1 - k / r) / 2
        else:
            pic.crop_top = pic.crop_bottom = (1 - r / k) / 2
    if rounded:
        pic.auto_shape_type = S.ROUNDED_RECTANGLE
        pic._element.spPr.find(qn("a:prstGeom")).find(qn("a:avLst")).append(
            parse_xml(f'<a:gd xmlns:a="{A}" name="adj" fmla="val {int(100000 * 0.1 / min(w, h))}"/>'))
    pic.name = name
    pic._element.nvPicPr.cNvPr.set("descr", alt)
    return pic


# ---------- アイコン ----------
def icon(s, name, x, y, size, col, where):
    v = ICONS.get(name)
    if not v:
        raise SpecError(f"{where}: アイコン「{name}」はありません。使える名前: {'、'.join(ICONS)}")
    pt = lambda a: "".join(f'<a:pt x="{a[i]}" y="{a[i + 1]}"/>' for i in range(0, len(a), 2))
    tag = {"M": "moveTo", "L": "lnTo", "C": "cubicBezTo"}
    paths = "".join('<a:path w="1600" h="1600">' + "".join(
        "<a:close/>" if q[0] == "Z" else f"<a:{tag[q[0]]}>{pt(q[1:])}</a:{tag[q[0]]}>" for q in p) + "</a:path>" for p in v["paths"])
    b = box(s, x, y, size, size, col, name=f"アイコン {name}")
    pr = b._element.spPr
    pr.replace(pr.find(qn("a:prstGeom")), parse_xml(
        f'<a:custGeom xmlns:a="{A}"><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst>{paths}</a:pathLst></a:custGeom>'))
    return b


def badge(s, x, y, d, where, mark=None, no=None, fill=MAIN):
    """丸の中にアイコンか番号を入れた目印。"""
    b = box(s, x, y, d, d, fill, shape=S.OVAL, name="目印")
    if mark:
        icon(s, mark, x + d * 0.24, y + d * 0.24, d * 0.52, WHITE, where)
    elif no is not None:
        put(b, str(no), round(d * 28), col=WHITE, bold=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return b


def round_box(s, x, y, w, h, fill, line=None, shadow=False, r=0.1, name=None):
    b = box(s, x, y, w, h, fill, line, S.ROUNDED_RECTANGLE, name)
    b.adjustments[0] = min(0.5, r / min(w, h))
    if shadow:
        b._element.spPr.append(parse_xml(
            f'<a:effectLst xmlns:a="{A}"><a:outerShdw blurRad="76200" dist="25400" dir="5400000" algn="t" rotWithShape="0">'
            '<a:srgbClr val="1F2937"><a:alpha val="18000"/></a:srgbClr></a:outerShdw></a:effectLst>'))
    return b


# ---------- ページの枠 ----------
def _decor(t, kind):
    """表紙と章扉の右側の模様。用途ごとに違う形にする。"""
    x = PANEL_X
    if kind == "rule":
        for dx, dy, k, c in ((0.5, 1.0, 2.6, SUB), (1.3, 3.0, 2.0, ACC), (0.4, 4.6, 1.5, PALE2)):
            box(t, x + dx, dy, k, k * 0.55, c, shape=S.PARALLELOGRAM, name="模様")
    elif kind == "topbar":
        for i in range(5):
            for j in range(8):
                box(t, x + 0.55 + i * 0.58, 1.3 + j * 0.62, 0.26, 0.26, ACC if (i, j) in ((3, 2), (1, 5)) else PALE2 if (i * 3 + j) % 4 == 0 else SUB, shape=S.OVAL, name="模様")
    elif kind == "pill":
        for dx, dy, w, h, c in ((0.55, 1.2, 2.6, 1.5, SUB), (1.1, 2.95, 2.1, 1.2, ACC), (0.55, 4.4, 1.4, 1.4, PALE2), (2.15, 4.4, 1.05, 1.4, SUB)):
            round_box(t, x + dx, dy, w, h, c, r=0.22, name="模様")
    elif kind == "band":
        for i, h in enumerate((1.2, 1.8, 2.3, 3.1, 4.2)):
            box(t, x + 0.5 + i * 0.56, 6.0 - h, 0.42, h, ACC if i == 4 else SUB, name="模様")
    else:
        for dx, dy, d, c in ((0.5, 1.1, 2.7, SUB), (1.7, 3.2, 1.7, ACC), (0.55, 4.2, 1.5, PALE2)):
            box(t, x + dx, dy, d, d, c, shape=S.OVAL, name="模様")


def _body(t, kind):
    if kind == "rule":
        box(t, MX, 1.05, W - MX * 2, 0.03, MAIN, name="見出しの線")
        box(t, MX, 1.03, 1.3, 0.07, ACC, name="見出しの線（強調）")
    elif kind == "topbar":
        box(t, 0, 0, W, 0.12, MAIN, name="上の帯")
        box(t, W - 3.2, 0, 3.2, 0.12, ACC, name="上の帯（強調）")
        box(t, MX, 1.05, W - MX * 2, 0.015, PALE2, name="見出しの線")
    elif kind == "pill":
        box(t, 0, 0, 0.22, H, SUB, name="左の帯")
        box(t, 0, 0, 0.22, 1.05, ACC, name="左の帯（強調）")
    elif kind == "band":
        box(t, 0, 0, W, 1.06, PALE, name="見出しの帯")
        box(t, 0, 0, 0.28, 1.06, MAIN, name="見出しの帯（左）")
        box(t, 0, 7.42, W, 0.08, MAIN, name="下の帯")
    else:
        box(t, 0, 0, W, H, MAIN, name="ふち")
        round_box(t, 0.13, 0.13, W - 0.26, H - 0.26, WHITE, r=0.22, name="紙面")
        box(t, MX, 1.05, 0.9, 0.05, ACC, name="見出しの線")


def _logo(lay, blob, r, right, top, mw, mh):
    w, h = min(mw, mh * r), min(mh, mw / r)
    blob.seek(0)
    _, rid = lay.part.get_or_add_image_part(blob)
    el = parse_xml(
        f'<p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="{A}" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:nvPicPr>'
        '<p:cNvPr id="900" name="ロゴ" descr="ロゴ"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr userDrawn="1"/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm>'
        f'<a:off x="{Inches(right - w)}" y="{Inches(top + (mh - h) / 2)}"/><a:ext cx="{Inches(w)}" cy="{Inches(h)}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
    lay.shapes._spTree.append(el)


LOGO_W, LOGO_H = 1.6, 0.5


def apply(prs, cfg, logo):
    """レイアウトに枠を描く。python-pptx はレイアウトへ直接描けないため、仮の資料で作って移す。"""
    tmp = Presentation()
    for lay in prs.slide_layouts:
        t = tmp.slides.add_slide(tmp.slide_layouts[6])
        if lay.name in (COVER, SECTION):
            if lay.name == COVER:
                box(t, PANEL_X, 0, W - PANEL_X, H, MAIN, name="右の面")
            _decor(t, cfg["frame"])
        elif lay.name in (BODY, TITLE_ONLY):
            _body(t, cfg["frame"])
        tree = lay.shapes._spTree
        for i, sh in enumerate(t.shapes):
            el = copy.deepcopy(sh._element)
            el.nvSpPr.cNvPr.set("id", str(700 + i))
            tree.insert(2 + i, el)
        if logo and lay.name == COVER:
            _logo(lay, *logo, MX + 2.8, 0.55, 2.8, 0.8)
            pic = tree[-1].spPr.find(qn("a:xfrm")).find(qn("a:off"))
            pic.set("x", str(Inches(MX)))
        elif logo and lay.name != SECTION:
            _logo(lay, *logo, W - MX, 0.36, LOGO_W, LOGO_H)
