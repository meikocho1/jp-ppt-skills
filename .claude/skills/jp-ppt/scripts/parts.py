"""文章・表・カード系のスライド部品。各関数は (c: Ctx, d: スライド定義) を受け取る。"""
from lxml import etree
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

import frames
from base import (ACC, COVER, COVER_PT, COVER_W, CW, GRAY, INK, LINE, MAIN, MX, PALE, PALE2, RULE, SECTION, SUB, W, WHITE, SpecError, box,
                  color, em, fit, items_of, layout, put, runs, text, text_h)

MID, TOP = MSO_ANCHOR.MIDDLE, MSO_ANCHOR.TOP
CENTER, LEFT, RIGHT = PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.RIGHT


class Ctx:
    """1枚分の描画先と、本文に使える領域。"""

    def __init__(self, slide, cfg, where, top, bottom, x=MX, w=CW, fill=False):
        self.s, self.cfg, self.where, self.top, self.bottom = slide, cfg, where, top, bottom
        self.x, self.w, self.fill = x, w, fill      # fill: 組み合わせの一部なので、枠いっぱいに描く
        self.body, self.floor = cfg["body"], cfg["floor"]

    @property
    def h(self):
        return self.bottom - self.top

    def fit(self, paras, w, h, size=None, floor=None, gap=0.35):
        size = size or self.body
        return fit(paras, w, h, size, min(floor or self.floor, size), self.where, gap)

    def grow(self, paras, w, h, gap=0.35):
        """文が少ないときは基準より少し大きくして、余白だらけに見えるのを防ぐ。"""
        return self.fit(paras, w, h, self.body + 3, self.floor, gap)

    def need(self, d, *keys):
        for k in keys:
            if not d.get(k):
                raise SpecError(f"{self.where}: 「{k}」が必要です")


def cover(prs, cfg, meta):
    s = prs.slides.add_slide(layout(prs, COVER))
    s.shapes.title.text = meta["title"]
    size = fit([meta["title"]], COVER_W, 1.6, COVER_PT, 24, "表紙の題")
    if size < COVER_PT:
        for p in s.shapes.title.text_frame.paragraphs:
            p.line_spacing = Pt(size * LINE)
            for r in p.runs:
                r.font.size = Pt(size)
    if meta.get("subtitle"):
        s.placeholders[1].text = meta["subtitle"]
    else:
        s.placeholders[1]._element.getparent().remove(s.placeholders[1]._element)
    if meta.get("cover_image"):
        frames.picture(s, cfg, meta["cover_image"], frames.PANEL_X, 0, W - frames.PANEL_X, 7.5, "表紙", meta.get("cover_alt", ""), name="表紙の画像")
    if meta.get("client"):
        text(s, MX, 1.6, COVER_W, 0.4, meta["client"], 18, name="宛名")
    low = [x for x in (meta.get("date"), meta.get("author")) if x]
    if low:
        text(s, MX, 5.5, COVER_W, 0.9, low, 16, name="日付・作成者")
    if meta.get("confidential"):
        b = box(s, MX + COVER_W - 2.0, 0.6, 2.0, 0.36, None, GRAY, name="取扱区分")
        put(b, meta["confidential"], 12, col=GRAY, align=CENTER, anchor=MID)
    if meta.get("cover_note"):
        n = meta["cover_note"]
        text(s, MX, 6.6, COVER_W, 0.6, n, fit([n], COVER_W, 0.6, 11, 9, "表紙の注記"), col=GRAY, name="表紙の注記")
    return s

def section(prs, cfg, d, no):
    s = prs.slides.add_slide(layout(prs, SECTION))
    s.shapes.title.text = d["title"]
    text(s, MX, 2.75, 1.8, 1.3, f"{no}", 66, col=WHITE, bold=True, anchor=MID, name="章番号")
    if d.get("lead"):
        s.placeholders[1].text = d["lead"]
    else:
        s.placeholders[1]._element.getparent().remove(s.placeholders[1]._element)
    return s


def agenda(c, d):
    c.need(d, "items")
    it, g = d["items"], 0.14
    rh = min(1.2, (c.h - g * (len(it) - 1)) / len(it))
    now = d.get("current")
    for i, t in enumerate(it):
        t, pg, sub = (t["t"], t.get("page"), t.get("sub")) if isinstance(t, dict) else (t, None, None)
        y = c.top + i * (rh + g)
        on = now is None or now == i + 1
        col = INK if on else "8A93A0"
        frames.round_box(c.s, c.x, y, c.w, rh, PALE if on else WHITE, None if on else PALE2, r=0.08, name=f"行{i + 1}")
        m = min(0.56, rh - 0.12)
        frames.badge(c.s, c.x + 0.2, y + (rh - m) / 2, m, c.where, no=i + 1, fill=MAIN if on else "8A93A0")
        tw = c.w * 0.42 if sub else c.w - 2.4
        text(c.s, c.x + 1.05, y, tw, rh, t, c.fit([t], tw, rh, 20, 14), col=col, bold=on, anchor=MID, name=f"項目{i + 1}")
        if sub:
            sx = c.x + 1.05 + tw + 0.2
            sw = c.x + c.w - sx - (1.0 if pg else 0.2)
            text(c.s, sx, y, sw, rh, sub, c.fit([sub], sw, rh - 0.08, 14, 11), col=col, anchor=MID, name=f"項目{i + 1}の説明")
        if pg:
            text(c.s, c.x + c.w - 1.2, y, 1.0, rh, f"P.{pg}", 14, col=GRAY, align=RIGHT, anchor=MID, name=f"頁{i + 1}")

def bullets(c, d):
    c.need(d, "items")
    side = d.get("side")
    w = c.w * 0.6 if side else c.w
    ps = items_of(d["items"])
    text(c.s, c.x, c.top, w, c.h, ps, c.fit(ps, w, c.h, gap=0.6), gap=0.6, name="本文")
    if side:
        x = c.x + w + 0.4
        sw = c.w - w - 0.4
        b = box(c.s, x, c.top, sw, c.h, PALE, name="補足")
        ps = ([f"**{side['title']}**"] if side.get("title") else []) + items_of(side.get("items"))
        put(b, ps, c.fit(ps, sw - 0.5, c.h - 0.4), align=LEFT, anchor=TOP, margin=0.25, em_col=MAIN)


def summary(c, d):
    """左に論点、右に結論を置く要約。rows: [{label, text}]"""
    c.need(d, "rows")
    rows, gap, lw = d["rows"], 0.14, 2.5
    rh = min(1.25, (c.h - gap * (len(rows) - 1)) / len(rows))
    tw = c.w - lw - 0.3
    size = min(c.fit([r["text"]], tw, rh - 0.1) for r in rows)
    ls = min(c.fit([r["label"]], lw - 0.3, rh - 0.1, c.body) for r in rows)
    for i, r in enumerate(rows):
        y = c.top + i * (rh + gap)
        put(box(c.s, c.x, y, lw, rh, MAIN, name=f"論点{i + 1}"), r["label"], ls, col=WHITE, bold=True, align=LEFT, anchor=MID, margin=0.15)
        put(box(c.s, c.x + lw, y, c.w - lw, rh, PALE, name=f"結論{i + 1}"), r["text"], size, align=LEFT, anchor=MID, margin=0.15)


def compare(c, d):
    """左右の対比（現状→今後、案A／案B）。left/right: {title, items}, arrow: 真偽"""
    c.need(d, "left", "right")
    g = 0.9 if d.get("arrow", True) else 0.4
    w = (c.w - g) / 2
    L, R = items_of(d["left"]["items"]), items_of(d["right"]["items"])
    size = min(c.grow(p, w - 0.5, c.h - 0.95, 0.6) for p in (L, R))
    bh = min(c.h - 0.55, max(2.2, max(text_h(p, w - 0.5, size, 0.6) for p in (L, R)) + 0.5))
    for i, (side, ps) in enumerate(((d["left"], L), (d["right"], R))):
        x = c.x + i * (w + g)
        put(box(c.s, x, c.top, w, 0.55, MAIN if i else SUB, name=f"{side['title']}の見出し"), side["title"],
            c.fit([side["title"]], w - 0.3, 0.45, c.body + 2), col=WHITE, bold=True, align=CENTER, anchor=MID)
        put(box(c.s, x, c.top + 0.55, w, bh, PALE, name=side["title"]), ps, size, align=LEFT, anchor=TOP, margin=0.25, gap=0.6)
    if d.get("arrow", True):
        box(c.s, c.x + w + 0.2, c.top + 0.55 + bh / 2 - 0.3, 0.5, 0.6, ACC, shape=MSO_SHAPE.RIGHT_ARROW, name="変化の矢印")


def table(c, d):
    """表。header, rows, widths(比率), highlight_col / highlight_row(0始まり), align: 列ごとの l/c/r"""
    c.need(d, "header", "rows")
    data = [d["header"]] + d["rows"]
    nc = len(d["header"])
    for i, r in enumerate(d["rows"]):
        if len(r) != nc:
            raise SpecError(f"{c.where}: 表の{i + 1}行目が{len(r)}列です（見出しは{nc}列）")
    ws = d.get("widths") or [max(3.0, min(22.0, max(em(r[j]) for r in data))) ** 0.75 for j in range(nc)]
    if len(ws) != nc or not all(isinstance(x, (int, float)) and x > 0 for x in ws):
        raise SpecError(f"{c.where}: widths は列の数（{nc}）だけ、0より大きい数で書いてください")
    ws = [x / sum(ws) * c.w for x in ws]
    pad = 0.09
    size, heights = c.body, None
    while size >= c.floor:
        heights = [max(text_h([str(x)], ws[j] - pad * 2, size) for j, x in enumerate(r)) + 0.16 for r in data]
        if sum(heights) <= c.h:
            break
        size -= 0.5
    else:
        raise SpecError(f"{c.where}: 表が入りません（{len(data)}行、最小{c.floor}pt）。行・列か文を減らすか、付録に分けてください")
    slack = min(1.6, c.h / sum(heights))          # 余白があれば行を少し広げる
    heights = [h * slack for h in heights]
    f = c.s.shapes.add_table(len(data), nc, Inches(c.x), Inches(c.top), Inches(c.w), Inches(sum(heights)))
    f.name = "表"
    t = f.table
    t._tbl.tblPr.set("bandRow", "0")
    def side(j):                                 # 数字は右、短い語や記号は中央、文は左
        col = [str(r[j]) for r in d["rows"]]
        return "r" if all(map(_num, col)) else "c" if nc > 2 and max(map(em, col)) <= 8 else "l"
    al = d.get("align") or ["l"] + [side(j) for j in range(1, nc)]
    for j, x in enumerate(ws):
        t.columns[j].width = Inches(x)
    for i, r in enumerate(data):
        t.rows[i].height = Inches(heights[i])
        for j, v in enumerate(r):
            cell = t.cell(i, j)
            cell.margin_left = cell.margin_right = Inches(pad)
            cell.margin_top = cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MID
            hot = d.get("highlight_col") == j or (i and d.get("highlight_row") == i - 1)
            cell.fill.solid()
            color(cell.fill.fore_color, (MAIN if i == 0 else PALE2 if hot else WHITE))
            p = cell.text_frame
            p.word_wrap = True
            runs(p.paragraphs[0], v, size, WHITE if i == 0 else INK, i == 0 or bool(hot and j == d.get("highlight_col")), ACC if i else WHITE)
            p.paragraphs[0].alignment = CENTER if i == 0 else {"l": LEFT, "c": CENTER, "r": RIGHT}[al[j]]
            _border(cell)


def _num(v):
    v = str(v).replace("**", "").strip()
    return bool(v) and (v in "-–—" or (any(ch.isdigit() for ch in v) and em(v) < 9 and v[0] in "0123456789+-−▲△±約¥"))


def _border(cell):
    pr = cell._tc.get_or_add_tcPr()
    for tag, on in (("a:lnL", 0), ("a:lnR", 0), ("a:lnT", 0), ("a:lnB", 1)):
        ln = etree.Element(qn(tag), w="9525" if on else "0")
        if on:
            etree.SubElement(etree.SubElement(ln, qn("a:solidFill")), qn("a:srgbClr")).set("val", RULE)
        else:
            etree.SubElement(ln, qn("a:noFill"))
        pr.insert(("a:lnL", "a:lnR", "a:lnT", "a:lnB").index(tag), ln)


def message(c, d):
    """1文だけを見せるスライド。text, sub"""
    c.need(d, "text")
    w = c.w - 1.6
    if c.fill:
        raise SpecError(f"{c.where}: 組み合わせの中では message の代わりに callout を使ってください")
    s1 = c.fit([d["text"]], w, 2.4, 40, 24)
    text(c.s, c.x + 0.8, c.top + 0.3, w, 2.4, d["text"], s1, col=MAIN, bold=True, align=CENTER, anchor=MID, name="メッセージ")
    if d.get("sub"):
        text(c.s, c.x + 0.8, c.top + 2.95, w, c.h - 3.0, d["sub"], c.fit([d["sub"]], w, c.h - 3.0, c.body + 2), align=CENTER, name="補足")


def code(c, d):
    """コード・設定・ログ。code, points（右の読みどころ）"""
    c.need(d, "code")
    lines = d["code"].rstrip("\n").split("\n")
    w = c.w * 0.62 if d.get("points") else c.w
    size = 18
    while size >= 11 and (max(em(x.replace("**", "xx")) for x in lines) * size / 72 > w - 0.5 or len(lines) * size * LINE_CODE / 72 > c.h - 0.4):
        size -= 0.5
    if size < 11:
        raise SpecError(f"{c.where}: コードが入りません（{len(lines)}行）。要点の行だけに絞ってください")
    ch = min(c.h, max(2.0, len(lines) * size * LINE_CODE / 72 + 0.45))
    b = box(c.s, c.x, c.top, w, ch, "1E2530", name="コード")
    put(b, lines, size, col="E6EAF0", align=LEFT, anchor=TOP, margin=0.25, gap=0, font="Consolas", em_col="FFC46B")
    if d.get("points"):
        x, pw = c.x + w + 0.4, c.w - w - 0.4
        ps = items_of(d["points"])
        text(c.s, x, c.top, pw, c.h, ps, c.fit(ps, pw, c.h, gap=0.6), gap=0.6, name="読みどころ")


LINE_CODE = 1.35


def closing(c, d):
    """次の一手。actions: [{what, who, when}], header: 表の見出し3つ / contact: 連絡先の行"""
    if d.get("actions"):
        body = [[str(i + 1), a["what"], a.get("who", ""), a.get("when", "")] for i, a in enumerate(d["actions"])]
        bottom = c.bottom
        if d.get("contact"):
            c.bottom -= 1.2
        table(c, dict(header=["No."] + d.get("header", ["実施事項", "担当", "期限"]), rows=body, widths=[0.7, 7, 2.4, 2], align=["c", "l", "l", "l"]))
        c.bottom = bottom
    if d.get("contact"):
        h = 1.0 if d.get("actions") else min(2.6, c.h)
        y = c.bottom - h if d.get("actions") else c.top
        b = box(c.s, c.x, y, c.w, h, PALE, name="連絡先")
        put(b, d["contact"], c.fit(d["contact"], c.w - 0.6, h - 0.3, c.body + 2), align=LEFT, anchor=MID, margin=0.3)
    if not d.get("actions") and not d.get("contact"):
        raise SpecError(f"{c.where}: closing には actions か contact が必要です")
