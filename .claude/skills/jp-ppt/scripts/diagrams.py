"""グラフと図のスライド部品。グラフはすべて PowerPoint 上で編集できるネイティブ形式。"""
from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE as X, XL_LABEL_POSITION as LP, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_THEME_COLOR as TC
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

import frames
from base import ACC, CW, GRAY, INK, MAIN, MX, PALE, PALE2, RULE, SUB, WHITE, SpecError, box, color, em, items_of, put, text, text_h
from parts import CENTER, LEFT, MID, RIGHT, TOP

KIND = {"column": X.COLUMN_CLUSTERED, "bar": X.BAR_CLUSTERED, "line": X.LINE_MARKERS, "stacked": X.COLUMN_STACKED,
        "stacked_bar": X.BAR_STACKED, "stacked100": X.COLUMN_STACKED_100, "doughnut": X.DOUGHNUT, "waterfall": X.COLUMN_STACKED}
SERIES = [MAIN, ACC, SUB, TC.ACCENT_5, TC.ACCENT_6]


def _waterfall(c, g):
    """values は差分。type を total にした項目は、そこまでの合計を表す。"""
    base, up, down, tot, cur = [], [], [], [], 0
    for n, it in enumerate(g["items"]):
        v = it["value"]
        if it.get("total"):
            if n and abs(cur - v) > 1e-6 * max(1, abs(v)) + 0.051:
                raise SpecError(f"{c.where}: 増減の合計 {cur:g} が「{it['name']}」の {v:g} と合いません")
            cur = v
            row = (0, None, None, v)
        else:
            nxt = cur + v
            row = (min(cur, nxt), v if v >= 0 else None, -v if v < 0 else None, None)
            cur = nxt
        if cur < 0 or row[0] < 0:
            raise SpecError(f"{c.where}: ゼロをまたぐ滝グラフは作れません。表か棒グラフにしてください")
        for a, b in zip((base, up, down, tot), row):
            a.append(b)
    cd = CategoryChartData(number_format=g.get("format", "#,##0"))
    cd.categories = [i["name"] for i in g["items"]]
    for n, v in (("土台", base), ("増加", up), ("減少", down), ("合計", tot)):
        cd.add_series(n, v)
    # 細い棒は中に数字が入らないので、棒の上に透明な系列を積んで数字を載せる
    top = max(b + max(x or 0 for x in r) for b, *r in zip(base, up, down, tot))
    thin = [i for i in range(len(base)) if tot[i] is None and (up[i] or down[i] or 0) < top * 0.07]
    cd.add_series("数字の位置", [top * 0.09 if i in thin else None for i in range(len(base))])
    return cd, thin


def _one(c, g, x, y, w, h):
    k = g.get("kind", "column")
    if k not in KIND:
        raise SpecError(f"{c.where}: グラフの kind は {' / '.join(KIND)} のどれかです")
    if g.get("title"):
        t = g["title"] + (f"（{g['unit']}）" if g.get("unit") else "")
        text(c.s, x, y, w, 0.36, t, c.fit([t], w, 0.36, 14, 11), bold=True, name="グラフの題")
        y, h = y + 0.42, h - 0.42
    if k == "waterfall":
        cd, thin = _waterfall(c, g)
    else:
        cd = CategoryChartData(number_format=g.get("format", "#,##0"))
        cd.categories = g["categories"]
        if len(g["categories"] if k == "doughnut" else g["series"]) > len(SERIES):
            raise SpecError(f"{c.where}: 色分けは {len(SERIES)} つまでです。小さいものは「その他」にまとめてください")
        for s in g["series"]:
            if len(s["values"]) != len(g["categories"]):
                raise SpecError(f"{c.where}: 系列「{s['name']}」の値が{len(s['values'])}個、項目が{len(g['categories'])}個です")
            cd.add_series(s["name"], s["values"])
    f = c.s.shapes.add_chart(KIND[k], Inches(x), Inches(y), Inches(w), Inches(h), cd)
    f.name = g.get("title", "グラフ")
    ch = f.chart
    fs = Pt(max(11, min(13, c.body - 1)))
    ch.font.size = fs
    ch.font.color.theme_color = INK
    ch.has_title = False
    multi = k != "waterfall" and (len(g["series"]) > 1 or k == "doughnut")
    ch.has_legend = multi
    if multi:
        ch.legend.position = XL_LEGEND_POSITION.RIGHT if k == "doughnut" else XL_LEGEND_POSITION.TOP
        ch.legend.include_in_layout = False
    p = ch.plots[0]
    fmt = g.get("format", "#,##0")
    if k != "doughnut":
        va, ca = ch.value_axis, ch.category_axis
        va.visible = k == "line"
        va.has_major_gridlines = k == "line"
        if k == "line":
            va.major_gridlines.format.line.color.rgb = RGBColor.from_string("E3E6EB")
            va.format.line.fill.background()
            va.tick_labels.number_format, va.tick_labels.number_format_is_linked = fmt, False
        if "min" in g:
            if k != "line":
                raise SpecError(f"{c.where}: 棒グラフの軸は 0 から始めます（min は折れ線だけ）")
            va.minimum_scale = g["min"]
        elif k != "line" and all((v or 0) >= 0 for s in p.series for v in s.values):
            va.minimum_scale = 0                  # 自動だと途中から始まり、差が大きく見えてしまう
        if "max" in g:
            va.maximum_scale = g["max"]
        ca.major_tick_mark = XL_TICK_MARK.NONE
        ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        ca.format.line.color.rgb = RGBColor.from_string(RULE)
        if k in ("bar", "stacked_bar"):
            ca.reverse_order = True
    if hasattr(p, "gap_width") and k != "line" and k != "doughnut":
        p.gap_width = 45 if k == "waterfall" else 60
        if k in ("column", "bar") and len(g["series"]) > 1:
            p.overlap = -5
    if k == "doughnut":
        s = p.series[0]
        for i in range(len(g["categories"])):
            pt = s.points[i]
            pt.format.fill.solid()
            pt.format.fill.fore_color.theme_color = SERIES[i]
        _labels(p, fmt, fs, WHITE, None)
        return
    if k == "waterfall":
        cols = [None, SUB, ACC, MAIN]
        for i, s in enumerate(p.series):
            if i == 0:
                s.format.fill.background()
                continue
            if i == 4:
                s.format.fill.background()
                for j in thin:
                    v = g["items"][j]["value"]
                    dl = s.points[j].data_label
                    dl.position = LP.INSIDE_BASE
                    r = dl.text_frame.paragraphs[0].add_run()
                    r.text = f"{'+' if v >= 0 else '▲'}{abs(v):,.{len(fmt.partition('.')[2])}f}"
                    r.font.size = fs
                    r.font.color.theme_color = INK
                continue
            s.format.fill.solid()
            s.format.fill.fore_color.theme_color = cols[i]
            # 細い棒の数字は隠す（条件付き書式の代わりに点ごとに消す）
            _labels(s, {1: "+" + fmt, 2: "▲" + fmt, 3: fmt}[i], fs, WHITE, LP.CENTER)
            for j in thin:
                _hide(s, j)
        return
    low = min(range(len(g["series"])), key=lambda i: sum(v or 0 for v in g["series"][i]["values"])) if len(g["series"]) > 1 else None
    for i, s in enumerate(p.series):
        col = SERIES[i]
        if k == "line":
            s.smooth = False
            s.format.line.color.theme_color = col
            s.format.line.width = Pt(2.5)
            s.marker.format.fill.solid()
            s.marker.format.fill.fore_color.theme_color = col
            s.marker.format.line.color.theme_color = col
        else:
            s.format.fill.solid()
            s.format.fill.fore_color.theme_color = col
            s.invert_if_negative = False
        for j in g.get("highlight", []) if len(g["series"]) == 1 and k != "line" else []:
            q = s.points[j].format.fill
            q.solid()
            q.fore_color.theme_color = ACC
        if g.get("labels", len(g["categories"]) * len(g["series"]) <= 16):
            st = k.startswith("stacked")
            _labels(s, fmt, fs, WHITE if st and col in (MAIN, ACC, TC.ACCENT_6) else INK, LP.CENTER if st else (LP.BELOW if i == low else LP.ABOVE) if k == "line" else LP.OUTSIDE_END)


def _hide(s, j):
    e = s.points[j].data_label._get_or_add_dLbl()
    for ch in list(e)[1:]:
        e.remove(ch)
    etree.SubElement(e, qn("c:delete")).set("val", "1")


def _labels(s, fmt, fs, col, pos):
    if hasattr(s, "has_data_labels"):
        s.has_data_labels = True
    dl = s.data_labels
    dl.show_value = True
    dl.number_format, dl.number_format_is_linked = fmt, False
    dl.font.size = fs
    color(dl.font.color, col)
    if pos is not None:
        dl.position = pos


def chart(c, d):
    """charts: 1〜3個。reading: 右側（2個以上なら下）の読み取り"""
    gs = d.get("charts") or ([d["chart"]] if d.get("chart") else [])
    if not 1 <= len(gs) <= 3:
        raise SpecError(f"{c.where}: charts は 1〜3 個です")
    rd = items_of(d.get("reading"))
    n, g = len(gs), 0.4
    if n == 1:
        w = c.w * 0.66 if rd else c.w
        _one(c, gs[0], c.x, c.top, w, c.h)
        if rd:
            x, rw = c.x + w + 0.3, c.w - w - 0.3
            b = box(c.s, x, c.top, rw, c.h, PALE, name="読み取り")
            put(b, rd, c.grow(rd, rw - 0.4, c.h - 0.4, 0.7), align=LEFT, anchor=MID, margin=0.2, gap=0.7)
        return
    rh = min(1.4, text_h(rd, c.w - 0.5, c.body) + 0.3) if rd else 0
    ch = c.h - (rh + 0.2 if rd else 0)
    w = (c.w - g * (n - 1)) / n
    for i, q in enumerate(gs):
        _one(c, q, c.x + i * (w + g), c.top, w, ch)
    if rd:
        b = box(c.s, c.x, c.bottom - rh, c.w, rh, PALE, name="読み取り")
        put(b, rd, c.fit(rd, c.w - 0.5, rh - 0.2), align=LEFT, anchor=MID, margin=0.2)


def process(c, d):
    """手順・流れ。steps: [{title, text | items, tag}] 2〜6個"""
    c.need(d, "steps")
    st, g = d["steps"], 0.12
    n = len(st)
    if not 2 <= n <= 6:
        raise SpecError(f"{c.where}: steps は 2〜6 個です（現在 {n}）")
    w = (c.w - g * (n - 1)) / n
    ts = min(c.fit([x["title"]], w - 0.85, 0.8, c.body + 1) for x in st)
    bd = [items_of(x["items"]) if x.get("items") else [x.get("text", "")] for x in st]
    tag = 0.42 if any(x.get("tag") for x in st) else 0
    ic = 0.95 if any(x.get("icon") for x in st) else 0
    bh = min(c.h - 1.15 - tag, 3.6 + ic)
    bs = min(c.grow(b, w - 0.4, bh - 0.3 - ic) for b in bd)
    bh = max(1.6, max(text_h(b, w - 0.4, bs) for b in bd) + 0.4 + ic)
    for i, x in enumerate(st):
        cx = c.x + i * (w + g)
        if x.get("tag"):
            text(c.s, cx, c.top, w, 0.36, x["tag"], c.fit([x["tag"]], w, 0.36, 14, 11), col=ACC, bold=True, align=CENTER, name=f"手順{i + 1}の札")
        a = box(c.s, cx, c.top + tag, w, 0.95, MAIN, shape=MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON, name=f"手順{i + 1}")
        a.adjustments[0] = 0.28
        put(a, x["title"], ts, col=WHITE, bold=True, align=CENTER, anchor=MID)
        y = c.top + tag + 1.1
        frames.round_box(c.s, cx, y, w - 0.1, bh, PALE, name=f"手順{i + 1}の地")
        if x.get("icon"):
            frames.badge(c.s, cx + (w - 0.1) / 2 - 0.36, y + 0.2, 0.72, c.where, x["icon"], fill=SUB)
        text(c.s, cx + 0.15, y + 0.15 + ic, w - 0.4, bh - 0.3 - ic, bd[i], bs, name=f"手順{i + 1}の内容")


def roadmap(c, d):
    """工程表。periods: 列名, lanes: [{name, bars: [{from, to, text, hot}]}]（from/to は 0 始まり・to を含む）, milestones: [{at, text}]"""
    c.need(d, "periods", "lanes")
    P, L, ms = d["periods"], d["lanes"], d.get("milestones", [])
    lw = 2.2
    pw = (c.w - lw) / len(P)
    top = c.top
    for i, p in enumerate(P):
        put(box(c.s, c.x + lw + i * pw, top, pw - 0.04, 0.42, MAIN, name=f"期間{p}"), p, c.fit([p], pw - 0.1, 0.4, c.body, 10), col=WHITE, bold=True, align=CENTER, anchor=MID)
    y = top + 0.52
    if ms:
        for m in ms:
            x = c.x + lw + m["at"] * pw
            box(c.s, x - 0.11, y + 0.02, 0.22, 0.22, ACC, shape=MSO_SHAPE.DIAMOND, name="節目")
            mw = min(2.4, em(m["text"]) * 12 / 72 + 0.15)
            left = x - 0.16 - mw >= c.x + lw          # 列の終わりの節目なので、その列の側に書く
            text(c.s, x - 0.16 - mw if left else x + 0.16, y - 0.04, mw, 0.34, m["text"], c.fit([m["text"]], mw, 0.34, 12, 10), col=ACC, bold=True,
                 align=RIGHT if left else LEFT, anchor=MID, name=f"節目 {m['text']}")
        y += 0.42
    rh = min(1.2, (c.bottom - y) / len(L))
    if rh < 0.38:
        raise SpecError(f"{c.where}: 工程の行が多すぎます（{len(L)}行）。まとめるか分けてください")
    ns = min(c.fit([l["name"]], lw - 0.2, rh - 0.08, c.body, 10.5) for l in L)
    for i, l in enumerate(L):
        ry = y + i * rh
        if i % 2 == 0:
            box(c.s, c.x, ry, c.w, rh, PALE, name=f"行{i + 1}の地")
        text(c.s, c.x + 0.1, ry, lw - 0.2, rh, l["name"], ns, bold=True, anchor=MID, name=l["name"])
        for b in l["bars"]:
            if not 0 <= b["from"] <= b["to"] < len(P):
                raise SpecError(f"{c.where}: 「{b['text']}」の期間 {b['from']}〜{b['to']} が列（0〜{len(P) - 1}）の外です")
            bx, bw = c.x + lw + b["from"] * pw + 0.04, (b["to"] - b["from"] + 1) * pw - 0.12
            put(box(c.s, bx, ry + 0.09, bw, rh - 0.18, ACC if b.get("hot") else SUB, name=b["text"]), b["text"],
                c.fit([b["text"]], bw - 0.1, rh - 0.2, 13, 10), col=WHITE, bold=True, align=CENTER, anchor=MID)


def arch(c, d):
    """構成図。layers: [{label, nodes: ["名前" | {id, text, hot}]}], links: [[元, 先, ラベル?]]"""
    c.need(d, "layers")
    L = d["layers"]
    lw, g = 1.9, 0.5 if d.get("links") else 0.2
    lh = min(1.35, (c.h - g * (len(L) - 1)) / len(L))
    if lh < 0.55:
        raise SpecError(f"{c.where}: 層が多すぎます（{len(L)}層）")
    pos = {}
    for i, l in enumerate(L):
        y = c.top + i * (lh + g)
        put(box(c.s, c.x, y, lw, lh, SUB, name=f"層 {l['label']}"), l["label"], c.fit([l["label"]], lw - 0.2, lh - 0.1), col=WHITE, bold=True, align=CENTER, anchor=MID)
        box(c.s, c.x + lw, y, c.w - lw, lh, PALE, name=f"層 {l['label']} の地")
        ns = [n if isinstance(n, dict) else {"text": n} for n in l["nodes"]]
        gap = 0.35
        nw = min(3.0, (c.w - lw - gap * (len(ns) + 1)) / len(ns))
        tot = nw * len(ns) + gap * (len(ns) - 1)
        x0 = c.x + lw + (c.w - lw - tot) / 2
        sz = min(c.fit([n["text"]], nw - 0.2, lh - 0.36, c.body - 1) for n in ns)
        for j, n in enumerate(ns):
            b = box(c.s, x0 + j * (nw + gap), y + 0.14, nw, lh - 0.28, ACC if n.get("hot") else WHITE, None if n.get("hot") else MAIN, name=n["text"].split("\n")[0])
            put(b, n["text"], sz, col=WHITE if n.get("hot") else INK, bold=bool(n.get("hot")), align=CENTER, anchor=MID, margin=0.06)
            key = n.get("id", n["text"])
            if key in pos:
                raise SpecError(f"{c.where}: 「{key}」が2つあります。id を付けて区別してください")
            pos[key] = (b, i, j)
    for k in d.get("links", []):
        a, b, lab = (k + [None])[:3]
        for q in (a, b):
            if q not in pos:
                raise SpecError(f"{c.where}: 線の端「{q}」が図にありません")
        (sa, ia, ja), (sb, ib, jb) = pos[a], pos[b]
        if abs(ia - ib) > 1 or (ia == ib and abs(ja - jb) != 1):
            raise SpecError(f"{c.where}: 「{a}」→「{b}」は隣り合っていないため線が他の箱を横切ります。層か並びを変えてください")
        cn = c.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 0, 0)
        cn.name = f"{a} → {b}"
        cn.begin_connect(sa, 2 if ib > ia else 0 if ib < ia else 3 if jb > ja else 1)
        cn.end_connect(sb, 0 if ib > ia else 2 if ib < ia else 1 if jb > ja else 3)
        _flat(cn)
        cn.line.width = Pt(1.75)
        cn.line.color.theme_color = MAIN
        _arrow(cn)
        if lab and ia != ib:
            mx, my = (cn.begin_x + cn.end_x) / 2 / 914400, (cn.begin_y + cn.end_y) / 2 / 914400
            tw = em(lab) * 13 / 72 + 0.16                # 線の上に白地で重ね、線と文字が混ざらないようにする
            put(box(c.s, mx - tw / 2, my - 0.15, tw, 0.3, WHITE, name=f"線のラベル {lab}"), lab, 13, align=CENTER, anchor=MID)


def _line(c, x1, y1, x2, y2, name):
    k = c.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    k.name = name
    _flat(k)
    k.line.color.theme_color = SUB
    k.line.width = Pt(1.5)


def _flat(cn):
    st = cn._element.find(qn("p:style"))        # 既定の影を外す
    if st is not None:
        cn._element.remove(st)


def _arrow(cn):
    etree.SubElement(cn.line._get_or_add_ln(), qn("a:tailEnd")).set("type", "triangle")


def tree(c, d):
    """論点・要因の分解。root, children: [{text, leaves: [...]}]"""
    c.need(d, "root", "children")
    ch = d["children"]
    cols = 3 if any(x.get("leaves") for x in ch) else 2
    g = 0.6
    w = [2.7, 3.6 if cols == 3 else c.w - 2.7 - g]
    w3 = c.w - sum(w) - 2 * g
    slot = c.h / len(ch)
    rh = slot - 0.16
    rs = c.fit([d["root"]], w[0] - 0.3, min(2.0, c.h) - 0.2, c.body + 2)
    r = box(c.s, c.x, c.top + c.h / 2 - min(1.0, c.h / 2), w[0], min(2.0, c.h), MAIN, name="問い")
    put(r, d["root"], rs, col=WHITE, bold=True, align=CENTER, anchor=MID, margin=0.12)
    tx, ty = c.x + w[0] + g / 2, c.top + c.h / 2
    _line(c, c.x + w[0], ty, tx, ty, "幹")
    if len(ch) > 1:
        _line(c, tx, c.top + 0.08 + rh / 2, tx, c.top + (len(ch) - 1) * slot + 0.08 + rh / 2, "幹（縦）")
    cs = min(c.fit([x["text"]], w[1] - 0.3, rh - 0.1) for x in ch)
    lv = [items_of(x.get("leaves")) for x in ch]
    ls = min((c.fit(p, w3 - 0.3, rh - 0.1, gap=0.2) for p in lv if p), default=c.body)
    for i, x in enumerate(ch):
        y = c.top + i * slot + 0.08
        b = box(c.s, c.x + w[0] + g, y, w[1], rh, PALE2 if x.get("hot") else PALE, name=x["text"][:20])
        put(b, x["text"], cs, bold=True, align=LEFT, anchor=MID, margin=0.15)
        _line(c, c.x + w[0] + g / 2, y + rh / 2, c.x + w[0] + g, y + rh / 2, f"枝{i + 1}")
        if lv[i]:
            lx = c.x + w[0] + w[1] + 2 * g
            q = box(c.s, lx, y, w3, rh, None, RULE, name=f"{x['text'][:12]}の内訳")
            put(q, lv[i], ls, align=LEFT, anchor=MID, margin=0.15, gap=0.2)
            _line(c, lx - g, y + rh / 2, lx, y + rh / 2, f"枝{i + 1}の内訳")


def matrix(c, d):
    """2軸の位置づけ。x: [左端, 右端], y: [下端, 上端], points: [{text, x, y, hot}]（0〜1）, reading"""
    c.need(d, "x", "y", "points")
    rd = items_of(d.get("reading"))
    w = c.w * 0.62 if rd else c.w * 0.8
    x0, y0, pw, ph = c.x + 1.3, c.top, w - 1.3, c.h - 0.45
    for i in range(2):
        for j in range(2):
            box(c.s, x0 + i * pw / 2, y0 + j * ph / 2, pw / 2 - 0.04, ph / 2 - 0.04, PALE2 if (i, j) == (1, 0) else PALE, name=f"象限{i}{j}")
    text(c.s, c.x, y0, 1.2, 0.7, d["y"][1], c.fit([d["y"][1]], 1.2, 0.7, 13, 10.5), align=RIGHT, bold=True, name="縦軸の上端")
    text(c.s, c.x, y0 + ph - 0.7, 1.2, 0.7, d["y"][0], c.fit([d["y"][0]], 1.2, 0.7, 13, 10.5), align=RIGHT, bold=True, anchor=MID, name="縦軸の下端")
    text(c.s, x0, y0 + ph + 0.06, pw / 2, 0.34, d["x"][0], 13, bold=True, name="横軸の左端")
    text(c.s, x0 + pw / 2, y0 + ph + 0.06, pw / 2, 0.34, d["x"][1], 13, bold=True, align=RIGHT, name="横軸の右端")
    placed = []
    for p in d["points"]:
        bw = min(2.3, em(p["text"]) * 13 / 72 + 0.3)
        bx = min(max(x0 + p["x"] * pw - bw / 2, x0 + 0.05), x0 + pw - bw - 0.1)
        by = min(max(y0 + (1 - p["y"]) * ph - 0.24, y0 + 0.05), y0 + ph - 0.55)
        for t, ox, oy, ow in placed:
            if abs(by - oy) < 0.5 and bx < ox + ow and ox < bx + bw:
                raise SpecError(f"{c.where}: 「{p['text']}」と「{t}」が重なります。座標を離してください")
        placed.append((p["text"], bx, by, bw))
        b = box(c.s, bx, by, bw, 0.48, ACC if p.get("hot") else MAIN, name=p["text"])
        put(b, p["text"], c.fit([p["text"]], bw - 0.1, 0.44, 13, 10.5), col=WHITE, bold=True, align=CENTER, anchor=MID)
    if rd:
        x, rw = c.x + w + 0.4, c.w - w - 0.4
        text(c.s, x, c.top, rw, c.h, rd, c.grow(rd, rw, c.h, 0.7), gap=0.7, name="読み取り")
