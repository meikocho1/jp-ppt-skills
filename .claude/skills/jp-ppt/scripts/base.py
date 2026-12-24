"""土台: テーマ・レイアウト・文字組みの計算。ページの枠は frames.py、図表の種類は parts.py にある。"""
import re
import unicodedata

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR as TC
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

W, H = 13.333, 7.5            # 16:9
MX = 0.6                      # 左右の余白
CW = W - MX * 2               # 本文の幅
LINE = 1.35                   # 行送り（文字サイズ比）。固定値で指定し、フォント差で行がずれるのを防ぐ
A = "http://schemas.openxmlformats.org/drawingml/2006/main"

# 用途ごとの既定。body=本文の基準pt, floor=これ以下には縮めない（根拠は references/research.md）
PRESETS = {
    "consulting": dict(frame="rule", card="line", body=14, floor=11, lead=16, colors=dict(main="1F3A5F", accent="C4533C", sub="597A96")),
    "dev":        dict(frame="topbar", card="line", body=18, floor=13, lead=18, colors=dict(main="0F4C5C", accent="B85C0E", sub="3F7A7B")),
    "sales":      dict(frame="pill", card="shadow", body=15, floor=12, lead=17, colors=dict(main="14746F", accent="C0560A", sub="398179")),
    "ir":         dict(frame="band", card="flat", body=14, floor=11, lead=16, colors=dict(main="17407A", accent="C43D50", sub="50739F")),
    "company":    dict(frame="border", card="shadow", body=16, floor=12, lead=18, colors=dict(main="2B4C7E", accent="BE570A", sub="55799F")),
}
FONT = "Meiryo"               # Windows / Mac どちらの Office にも入っている


class SpecError(ValueError):
    """スライド定義の誤り。どのスライドの何を直すかを必ず書く。"""


# ---------- 文字の幅と収まり ----------
def plain(t):
    return re.sub(r"\*\*(.+?)\*\*", r"\1", str(t))


def em(t):
    """文字列の幅（全角=1.0）。半角は Meiryo の実測に近い 0.6 で見積もる。"""
    return sum(1.0 if unicodedata.east_asian_width(c) in "FWA" else 0.6 for c in plain(t))


NO_HEAD = "、。，．）」』】〉》〕］・：；！？ー々ぁぃぅぇぉっゃゅょァィゥェォッャュョ%％),.!?:;"


def wrap(t, width_in, size):
    """折り返しを再現し、行ごとの幅（全角=1.0）を返す。割り算で数えると、狭い枠で禁則や英単語の分だけ足りなくなる。"""
    cap = max(1.0, width_in * 72 / size * 0.98)
    out = []
    for line in plain(t).split("\n"):
        x, prev = 0.0, 0.0
        # 英数字の連なりは途中で折れない。行頭に来られない文字は、直前の文字ごと次の行へ送られる
        for tok in re.findall(r"[!-~]+|.", line):
            w = em(tok)
            if x + w <= cap:
                x += w
            elif w > cap:
                out += ([x] if x else []) + [cap] * int(w // cap)
                x = w % cap
            else:
                carry = prev if tok[0] in NO_HEAD else 0
                out.append(x - carry)
                x = w + carry
            prev = w if len(tok) == 1 else 0.0
        out.append(x)
    return out


def n_lines(t, width_in, size):
    return len(wrap(t, width_in, size))


def text_h(paras, width_in, size, gap=0.35):
    """段落リストの高さ(in)。paras は文字列か (文字列, インデント段) のリスト。"""
    h = 0.0
    for p in paras:
        t, lv = p if isinstance(p, tuple) else (p, None)
        ind = 0 if lv is None else size / 72 * (1.1 + lv)
        h += n_lines(t, width_in - ind, size) * size * LINE / 72 + size * gap / 72
    return h - size * gap / 72 if paras else 0


def fit(paras, w, h, size, floor, where, gap=0.35):
    """収まる最大の pt を返す。floor でも入らなければ、削る必要があるので止める。"""
    s = size
    while s >= floor:
        if text_h(paras, w, s, gap) <= h + 0.01:
            return s
        s -= 0.5
    over = text_h(paras, w, floor, gap) / max(h, 0.01)
    head = plain(paras[0][0] if isinstance(paras[0], tuple) else paras[0])[:20]
    raise SpecError(f"{where}: 「{head}…」が枠に入りません（最小{floor}ptで枠の{over:.0%}）。文を削るか、スライドを分けてください")


# ---------- 図形と文字 ----------
def color(font_or_fill, c):
    if isinstance(c, str):
        font_or_fill.rgb = RGBColor.from_string(c)
    else:
        theme, bright = c if isinstance(c, tuple) else (c, 0)
        font_or_fill.theme_color = theme
        if bright:
            font_or_fill.brightness = bright


MAIN, ACC, SUB = TC.ACCENT_1, TC.ACCENT_2, TC.ACCENT_3
INK, WHITE = TC.TEXT_1, TC.BACKGROUND_1
PALE, PALE2 = TC.BACKGROUND_2, TC.ACCENT_4   # 主色を白に混ぜた淡色と中間色（_theme で計算）
GRAY = "6B7280"
RULE = "C9CED6"


def runs(p, text, size, col=INK, bold=False, em_col=None, font=None):
    """**強調** を太字＋強調色にして段落へ入れる。"""
    # 書体を指定するのはコードだけ。x**2 のような記号を強調と取り違えないよう、そのまま出す
    for i, seg in enumerate([str(text)] if font else re.split(r"\*\*(.+?)\*\*", str(text))):
        if not seg:
            continue
        for j, s in enumerate(seg.split("\n")):
            if j:
                p.add_line_break()
            r = p.add_run()
            r.text = s
            r.font.size = Pt(size)
            r.font.bold = bold or i % 2 == 1
            color(r.font.color, em_col if (i % 2 == 1 and em_col is not None) else col)
            if font:
                r.font.name = font
    p.line_spacing = Pt(size * LINE)


def bullet(p, size, lv):
    ppr = p._p.get_or_add_pPr()
    ind = int(Pt(size * 1.1))
    ppr.set("marL", str(ind + int(Pt(size)) * lv))
    ppr.set("indent", str(-ind))
    for tag, attrs in (("buFont", {"typeface": "Arial"}), ("buChar", {"char": "–" if lv else "•"})):
        e = etree.SubElement(ppr, f"{{{A}}}{tag}")
        for k, v in attrs.items():
            e.set(k, v)


def put(shape_or_tf, paras, size, col=INK, bold=False, align=None, anchor=None, gap=0.35,
        margin=0.0, em_col=ACC, font=None):
    tf = getattr(shape_or_tf, "text_frame", shape_or_tf)
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(margin)
    tf.margin_top = tf.margin_bottom = Inches(margin / 2)
    if anchor is not None:
        tf.vertical_anchor = anchor
    paras = [paras] if isinstance(paras, (str, tuple)) else paras
    for i, item in enumerate(paras):
        t, lv = item if isinstance(item, tuple) else (item, None)
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align is not None:
            p.alignment = align
        if i:
            p.space_before = Pt(size * gap)
        runs(p, t, size, col, bold, em_col, font)
        if lv is not None:
            bullet(p, size, lv)


def box(s, x, y, w, h, fill=None, line=None, shape=MSO_SHAPE.RECTANGLE, name=None):
    b = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        b.fill.background()
    else:
        b.fill.solid()
        color(b.fill.fore_color, fill)
    if line is None:
        b.line.fill.background()
    else:
        color(b.line.color, line)
        b.line.width = Pt(1)
    st = b._element.find(qn("p:style"))
    if st is not None:                     # 既定の影と青枠を持ち込ませない
        b._element.remove(st)
    if name:
        b.name = name
    return b


def text(s, x, y, w, h, paras, size, name=None, **kw):
    t = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        t.name = name
    put(t, paras, size, **kw)
    return t


def items_of(v):
    """["文", {"t": "文", "sub": [...]}] を (文字列, 段) の列にする。"""
    out = []
    for i in v or []:
        if isinstance(i, dict):
            out.append((i["t"], 0))
            out += [(x, 1) for x in i.get("sub", [])]
        else:
            out.append((i, 0))
    return out


# ---------- テーマとレイアウト ----------
def mix(hex_, white):
    """白を white の割合で混ぜる。テーマの明度補正は彩度が上がりすぎるため、先に計算しておく。"""
    return "".join(f"{round(int(hex_[i:i + 2], 16) * (1 - white) + 255 * white):02X}" for i in (0, 2, 4))


def _lum(hex_):
    f = lambda v: v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    return sum(k * f(int(hex_[i:i + 2], 16) / 255) for k, i in ((0.2126, 0), (0.7152, 2), (0.0722, 4)))

def contrast(hex_):
    """白との明暗差（WCAG）。白文字を載せる色は 4.5 以上が要る。"""
    return 1.05 / (_lum(hex_) + 0.05)

def darken(hex_):
    """色味を保ったまま、白文字が読める濃さまで暗くする。"""
    k = 1.0
    while contrast(out := "".join(f"{round(int(hex_[i:i + 2], 16) * k):02X}" for i in (0, 2, 4))) < 4.5:
        k -= 0.02
    return out

def brand_color(key, v):
    h = str(v).lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", h):
        raise SpecError(f"theme.{key} は 1F3A5F のような6桁で書いてください（現在: {v}）")
    if contrast(h) < 4.5:
        raise SpecError(f"theme.{key} の {h} は明るすぎて、上に載せる白文字が読めません。同じ色味の {darken(h)} なら使えます")
    return h

def _theme(prs, colors, font):
    part = prs.slide_master.part.part_related_by(RT.THEME)
    root = etree.fromstring(part.blob)
    vals = dict(dk1="222B36", lt1="FFFFFF", dk2=colors["main"], lt2=mix(colors["main"], 0.92), accent1=colors["main"],
                accent2=colors["accent"], accent3=colors["sub"], accent4=mix(colors["main"], 0.76), accent5="B8A15A",
                accent6="7D6B91", hlink=colors["main"], folHlink=colors["sub"])
    scheme = root.find(f".//{{{A}}}clrScheme")
    for k, v in vals.items():
        e = scheme.find(f"{{{A}}}{k}")
        for c in list(e):
            e.remove(c)
        etree.SubElement(e, f"{{{A}}}srgbClr").set("val", v)
    for tag in ("majorFont", "minorFont"):
        f = root.find(f".//{{{A}}}{tag}")
        f.find(f"{{{A}}}latin").set("typeface", font)
        f.find(f"{{{A}}}ea").set("typeface", font)
        for e in f.findall(f"{{{A}}}font"):
            if e.get("script") == "Jpan":
                e.set("typeface", font)
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _place(ph, x, y, w, h):
    ph.left, ph.top, ph.width, ph.height = (Inches(v) for v in (x, y, w, h))


def _style(ph, size, bold, col, anchor, align="l"):
    """レイアウト側に書式を持たせる。スライドでは上書きしないので、一括で変えられる。"""
    body = ph._element.txBody
    bp = body.find(qn("a:bodyPr"))
    for c in list(bp):
        bp.remove(c)
    for k, v in dict(lIns="0", rIns="0", tIns="0", bIns="0", anchor=anchor).items():
        bp.set(k, v)
    ls = body.find(qn("a:lstStyle"))
    for c in list(ls):
        ls.remove(c)
    l1 = etree.SubElement(ls, qn("a:lvl1pPr"))
    l1.set("algn", align)
    l1.set("marL", "0")
    l1.set("indent", "0")
    sp = etree.SubElement(etree.SubElement(l1, qn("a:lnSpc")), qn("a:spcPts"))
    sp.set("val", str(int(size * LINE * 100)))
    etree.SubElement(etree.SubElement(l1, qn("a:spcBef")), qn("a:spcPts")).set("val", "0")
    etree.SubElement(l1, qn("a:buNone"))
    d = etree.SubElement(l1, qn("a:defRPr"))
    d.set("sz", str(int(size * 100)))
    d.set("b", "1" if bold else "0")
    etree.SubElement(etree.SubElement(d, qn("a:solidFill")), qn("a:schemeClr")).set("val", col)


COVER, BODY, SECTION, TITLE_ONLY = "表紙", "見出し＋リード文", "章扉", "見出しのみ"
TITLE_PT, COVER_PT, COVER_W = 24, 34, 8.5


def new_deck(cfg):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    _theme(prs, cfg["colors"], cfg["font"])
    keep = {0: COVER, 1: BODY, 2: SECTION, 5: TITLE_ONLY}
    lays = list(prs.slide_layouts)
    for i, lay in enumerate(lays):
        if i not in keep:
            prs.slide_layouts.remove(lay)
            continue
        lay.name = keep[i]
        for ph in list(lay.placeholders):
            if ph.placeholder_format.idx in (10, 11):      # 日付・フッターは使わない
                ph._element.getparent().remove(ph._element)
            elif ph.placeholder_format.idx == 12:
                _place(ph, W - MX - 0.8, 7.08, 0.8, 0.25)
                _style(ph, 10, False, "tx1", "ctr", "r")
    for ph in list(prs.slide_master.placeholders):
        if ph.placeholder_format.idx in (2, 3):
            ph._element.getparent().remove(ph._element)
    m = {ph.placeholder_format.type: ph for ph in prs.slide_master.placeholders}
    for t, ph in m.items():
        n = str(t)
        if n.startswith("TITLE"):
            _place(ph, MX, 0.4, cfg["tw"], 0.62)
        elif n.startswith("BODY"):
            _place(ph, MX, 1.95, CW, 4.7)
        else:
            _place(ph, W - MX - 0.8, 7.08, 0.8, 0.25)
    by = {l.name: {p.placeholder_format.idx: p for p in l.placeholders} for l in prs.slide_layouts}
    _place(by[COVER][0], MX, 2.2, COVER_W, 1.6);        _style(by[COVER][0], COVER_PT, True, "accent1", "b")
    _place(by[COVER][1], MX, 3.95, COVER_W, 0.8);       _style(by[COVER][1], 18, False, "tx1", "t")
    _place(by[SECTION][0], MX + 2.0, 2.9, 6.9, 1.0);      _style(by[SECTION][0], 32, True, "bg1", "ctr")
    _place(by[SECTION][1], MX + 2.0, 4.0, 6.9, 1.0);      _style(by[SECTION][1], 16, False, "bg1", "t")
    _place(by[BODY][0], MX, 0.4, cfg["tw"], 0.62);               _style(by[BODY][0], TITLE_PT, True, "accent1", "ctr")
    _place(by[BODY][1], MX, 1.16, CW, 0.66);               _style(by[BODY][1], cfg["lead"], False, "tx1", "t")
    _place(by[TITLE_ONLY][0], MX, 0.4, cfg["tw"], 0.62);         _style(by[TITLE_ONLY][0], TITLE_PT, True, "accent1", "ctr")
    for l in prs.slide_layouts:
        if l.name == SECTION:
            l.background.fill.solid()
            l.background.fill.fore_color.theme_color = MAIN
    return prs


def layout(prs, name):
    return next(l for l in prs.slide_layouts if l.name == name)


def page_number(slide):
    """レイアウトのページ番号をスライドに出す（python-pptx は自動では複製しない）。"""
    import copy
    for ph in slide.slide_layout.placeholders:
        if ph.placeholder_format.idx == 12:
            slide.shapes._spTree.append(copy.deepcopy(ph._element))
