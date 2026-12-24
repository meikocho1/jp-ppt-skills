"""カード・数字・箇条・画像の部品。単独でも、mix で1ページに組み合わせても使える。"""
from pptx.util import Pt

import frames
from base import ACC, GRAY, INK, MAIN, PALE, PALE2, RULE, SUB, WHITE, SpecError, box, color, em, items_of, put, text, text_h
from parts import CENTER, LEFT, MID, TOP


def surface(c, x, y, w, h, name):
    """カードの地。用途ごとの見た目（flat / line / shadow）に合わせる。"""
    k = c.cfg["card"]
    if k == "flat":
        return box(c.s, x, y, w, h, PALE, name=name)
    return frames.round_box(c.s, x, y, w, h, WHITE, PALE2, k == "shadow", name=name)


def grid(c, n, cols, g):
    rows = -(-n // cols)
    return rows, (c.w - g * (cols - 1)) / cols, (c.h - g * (rows - 1)) / rows


def cards(c, d):
    """並列の要素。cards: [{title, text | items, tag, icon, value, unit, image, alt}] 2〜6個。numbered: 番号の丸, cols: 列数"""
    c.need(d, "cards")
    cs, g, pad = d["cards"], 0.22, 0.2
    n = len(cs)
    if not 2 <= n <= 6:
        raise SpecError(f"{c.where}: cards は 2〜6 個です（現在 {n}）")
    cols = d.get("cols") or (1 if c.w < 5 else n if n <= 3 or c.h < 2.6 else 2 if n == 4 else 3)
    rows, w, h = grid(c, n, cols, g)
    iw = w - pad * 2
    mark = any(x.get("icon") for x in cs) or d.get("numbered")
    ms = 0.62 if h > 1.5 else 0.5
    hx = ms + 0.15 if mark else 0
    tag = 0.28 if any(x.get("tag") for x in cs) else 0
    img = min(h * 0.45, w * 0.6) if any(x.get("image") for x in cs) else 0
    ts = min(c.fit([x["title"]], iw - hx, min(0.85, h * 0.45), c.body + 3) for x in cs)
    th = max(text_h([x["title"]], iw - hx, ts) for x in cs)
    head = max(ms if mark else 0, tag + th)
    vh = 0.72 if any(x.get("value") for x in cs) else 0
    body = [items_of(x["items"]) if x.get("items") else [x.get("text", "")] for x in cs]
    used = pad + img + head + 0.12 + vh
    has = any(x.get("items") or x.get("text") for x in cs)
    bh = h - used - pad * 0.6
    bs = min(c.grow(b, iw, bh) for b in body) if has else c.body
    if not c.fill:                                # 単独で使うときは中身に合わせて箱を詰める
        bh = max(text_h(b, iw, bs) for b in body) + 0.1 if has else 0
        h = min(h, max(2.4 if rows == 1 else 1.9, used + bh + pad))
    for i, x in enumerate(cs):
        cx, cy = c.x + (i % cols) * (w + g), c.top + (i // cols) * (h + g)
        nm = f"カード{i + 1}"
        surface(c, cx, cy, w, h, nm)
        if x.get("image"):
            frames.picture(c.s, c.cfg, x["image"], cx + 0.08, cy + 0.08, w - 0.16, img, c.where, x.get("alt", ""), name=nm + "の画像")
        y = cy + pad + img
        if mark:
            frames.badge(c.s, cx + pad, y + (head - ms) / 2, ms, c.where, x.get("icon"), i + 1, ACC if x.get("hot") else MAIN)
        ty = y + (head - tag - th) / 2
        if x.get("tag"):
            text(c.s, cx + pad + hx, ty, iw - hx, tag, x["tag"], 12, col=ACC, bold=True, name=nm + "の札")
        text(c.s, cx + pad + hx, ty + tag, iw - hx, th, x["title"], ts, col=MAIN, bold=True, name=nm + "の見出し")
        y += head + 0.08
        if x.get("value"):
            number(c, cx + pad, y, iw, vh, x["value"], x.get("unit", ""), 34, ACC, nm + "の数字")
        if has:
            text(c.s, cx + pad, y + vh + 0.04, iw, bh, body[i], bs, name=nm + "の本文")


def number(c, x, y, w, h, v, unit, size, col, name):
    size = min(size, int(h * 72 / 1.35), int(w * 72 / (em(str(v)) + em(unit) * 0.5) * 0.84))    # 太字の数字は幅が広い
    t = text(c.s, x, y, w, h, str(v), size, col=col, bold=True, anchor=MID, name=name)
    if unit:
        r = t.text_frame.paragraphs[0].add_run()
        r.text = unit
        r.font.size, r.font.bold = Pt(round(size * 0.5)), True
        color(r.font.color, col)


def kpi(c, d):
    """大きな数字。items: [{value, unit, label, delta, note, icon}] 1〜6個。cols: 列数"""
    c.need(d, "items")
    it, g, pad = d["items"], 0.22, 0.2
    n = len(it)
    cols = d.get("cols") or (1 if c.w < 4.5 else n if n <= 4 else 3)
    rows, w, h = grid(c, n, cols, g)
    if not c.fill:
        h = min(h, 3.3)
    if h < 1.0:
        raise SpecError(f"{c.where}: 数字の枠が低すぎます。項目を減らすか、枠を広げてください")
    iw = w - pad * 2
    ic = 0.42 if any(x.get("icon") for x in it) else 0
    lh = 0.44 if ic else 0.36
    dh = 0.32 if any(x.get("delta") for x in it) else 0
    has = any(x.get("note") for x in it)
    nh = min(0.8, max(0.26, (h - lh - dh) * 0.3)) if has else 0
    vh = h - pad * 1.3 - lh - dh - nh
    if vh > 1.15:                                 # 数字の周りだけ間延びしないように、余りは補足へ回す
        nh, vh = nh + (min(0.35, vh - 1.15) if has else 0), 1.15
    y0 = max(pad * 0.7, (h - lh - vh - dh - nh) / 2)
    vs = min(54, int(vh * 72 / 1.35), *(int(iw * 72 / (em(str(x["value"])) + em(x.get("unit", "")) * 0.5) * 0.84) for x in it))
    ls = min(c.fit([x["label"]], iw - (ic + 0.1 if ic else 0), lh, c.body, 10.5) for x in it)
    ns = min((c.fit([x["note"]], iw, nh, min(c.body, 13), 10) for x in it if x.get("note")), default=11)
    for i, x in enumerate(it):
        cx, cy, nm = c.x + (i % cols) * (w + g), c.top + (i // cols) * (h + g), f"指標{i + 1}"
        surface(c, cx, cy, w, h, nm)
        y = cy + y0
        if x.get("icon"):
            frames.badge(c.s, cx + pad, y, ic, c.where, x["icon"], fill=SUB)
        text(c.s, cx + pad + (ic + 0.1 if ic else 0), y, iw - (ic + 0.1 if ic else 0), lh, x["label"], ls, bold=True, anchor=MID, name=nm + "の名前")
        number(c, cx + pad, y + lh, iw, vh, x["value"], x.get("unit", ""), vs, MAIN, nm + "の値")
        if x.get("delta"):
            text(c.s, cx + pad, y + lh + vh, iw, dh, x["delta"], c.fit([x["delta"]], iw, dh, c.body, 10.5), col=ACC, bold=True, name=nm + "の増減")
        if x.get("note"):
            text(c.s, cx + pad, y + lh + vh + dh, iw, nh, x["note"], ns, col=GRAY, name=nm + "の補足")


def points(c, d):
    """目印つきの要点。items: [{title, text, icon}] 2〜6個。icon がなければ番号の丸"""
    c.need(d, "items")
    it = d["items"]
    n = len(it)
    rh = c.h / n if c.fill else min(1.25, c.h / n)
    ms = min(0.66, rh - 0.2)
    if ms < 0.34:
        raise SpecError(f"{c.where}: 要点が多すぎます（{n}個）。減らすか、枠を広げてください")
    tx, tw = c.x + ms + 0.22, c.w - ms - 0.22
    ts = min(c.fit([x["title"]], tw, rh * 0.5, c.body + 2, 11) for x in it)
    th = max(text_h([x["title"]], tw, ts) for x in it)
    bh = rh - th - 0.16
    bs = min((c.fit([x["text"]], tw, bh, c.body) for x in it if x.get("text")), default=c.body)
    for i, x in enumerate(it):
        y = c.top + i * rh
        t2 = text_h([x["text"]], tw, bs) if x.get("text") else 0
        y1 = y + (rh - th - t2 - (0.04 if t2 else 0)) / 2
        frames.badge(c.s, c.x, y + (rh - ms) / 2, ms, c.where, x.get("icon"), i + 1, ACC if x.get("hot") else MAIN)
        text(c.s, tx, y1, tw, th, x["title"], ts, col=MAIN, bold=True, name=f"要点{i + 1}の見出し")
        if t2:
            text(c.s, tx, y1 + th + 0.04, tw, t2, x["text"], bs, name=f"要点{i + 1}の本文")
        if i < n - 1:
            box(c.s, tx, y + rh - 0.01, tw, 0.012, RULE, name="区切り")


def image(c, d):
    """画像。src: ファイル, alt: 説明, fit: cover（切り抜く）/ contain（全体を見せる）, caption / 写真が無いときは icon: 絵柄, text: 添える語"""
    cap = 0.32 if d.get("caption") else 0
    h = c.h - cap
    if d.get("src"):
        frames.picture(c.s, c.cfg, d["src"], c.x, c.top, c.w, h, c.where, d.get("alt") or d.get("caption", ""), d.get("fit") != "contain", c.cfg["card"] != "flat")
    elif d.get("icon"):
        frames.round_box(c.s, c.x, c.top, c.w, h, MAIN, name="絵柄の地")
        k = min(c.w, h) * (0.52 if d.get("text") else 0.66)
        x, y = c.x + (c.w - k) / 2, c.top + (h - k) / 2 - (0.35 if d.get("text") else 0)
        frames.badge(c.s, x, y, k, c.where, d["icon"], fill=SUB)
        if d.get("text"):
            text(c.s, c.x + 0.2, y + k + 0.12, c.w - 0.4, 0.7, d["text"], c.fit([d["text"]], c.w - 0.4, 0.7, c.body + 2), col=WHITE, bold=True, align=CENTER, em_col=WHITE, name="絵柄の語")
    else:
        raise SpecError(f"{c.where}: image には src（画像ファイル）か icon（絵柄）が必要です")
    if cap:
        text(c.s, c.x, c.top + h + 0.04, c.w, cap, d["caption"], c.fit([d["caption"]], c.w, cap, 11, 9), col=GRAY, align=CENTER, name="画像の説明")


def callout(c, d):
    """目立たせる枠。text, sub, icon。tone: dark（主色の地）/ pale"""
    c.need(d, "text")
    dark = d.get("tone", "dark") == "dark"
    frames.round_box(c.s, c.x, c.top, c.w, c.h, MAIN if dark else PALE, name="囲み")
    k = min(0.9, c.h - 0.3) if d.get("icon") else 0
    side = c.w > c.h * 1.8                        # 横長ならアイコンは左、縦長なら上
    x, w = (c.x + 0.25 + (k + 0.25 if k else 0), c.w - 0.5 - (k + 0.25 if k else 0)) if side else (c.x + 0.25, c.w - 0.5)
    y, h = (c.top + 0.1, c.h - 0.2) if side else (c.top + 0.15 + (k + 0.15 if k else 0), c.h - 0.3 - (k + 0.15 if k else 0))
    sub = d.get("sub")
    s1 = c.fit([d["text"]], w, h * (0.6 if sub else 1), c.body + 12, c.body)
    h1 = text_h([d["text"]], w, s1)
    s2 = c.fit([sub], w, h - h1 - 0.08, c.body) if sub else 0
    h2 = text_h([sub], w, s2) + 0.08 if sub else 0
    y += (h - h1 - h2) / 2
    if k:                                         # 縦長では、アイコンと文をひとまとまりにして中央に置く
        frames.badge(c.s, c.x + 0.25 if side else c.x + (c.w - k) / 2, c.top + (c.h - k) / 2 if side else y - k - 0.15, k, c.where, d["icon"], fill=SUB)
    al = LEFT if side else CENTER
    text(c.s, x, y, w, h1, d["text"], s1, col=WHITE if dark else MAIN, bold=True, align=al, anchor=TOP, em_col=WHITE if dark else ACC, name="囲みの文")
    if sub:
        text(c.s, x, y + h1 + 0.08, w, h2 - 0.08, sub, s2, col=WHITE if dark else INK, align=al, em_col=WHITE if dark else ACC, name="囲みの補足")


def heading(c, t):
    """枠ごとの小見出し。描いた分だけ領域を下げる。"""
    if c.cfg["frame"] in ("rule", "band"):
        put(box(c.s, c.x, c.top, c.w, 0.38, SUB, name="小見出し"), t, c.fit([t], c.w - 0.2, 0.36, c.body, 11), col=WHITE, bold=True, align=CENTER, anchor=MID, em_col=WHITE)
    else:
        box(c.s, c.x, c.top + 0.06, 0.1, 0.26, ACC, name="小見出しの印")
        text(c.s, c.x + 0.2, c.top, c.w - 0.2, 0.38, t, c.fit([t], c.w - 0.2, 0.38, c.body + 1, 11), col=MAIN, bold=True, anchor=MID, name="小見出し")
    c.top += 0.5
