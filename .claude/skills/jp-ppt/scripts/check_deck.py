"""できあがった .pptx の検査と、見出しだけの通し読み用リスト。

使い方: uv run --with python-pptx python check_deck.py deck.pptx --category <consulting|dev|sales|ir|company>
FAIL があれば終了コード 1。WARN は直すか、残す理由を報告する。
"""
import argparse
import re
import sys
from collections import Counter

from pptx import Presentation
from pptx.enum.text import PP_ALIGN

from base import wrap

FLOOR_PT = 8.5
LEAD_PT = 16
DUMMY = re.compile(r"TODO|TBD|XXX|ダミー|サンプルテキスト|ここに.{0,12}(?:入力|入れ|記入|記載|挿入)|○○|〇〇|●●|lorem", re.I)
FRAME_NAMES = ("フッター", "出典・注記", "このページの結論", "章の表示")
JP = re.compile(r"[ぁ-んァ-ヶ一-龥]")


def shapes(coll):
    for s in coll:
        if s.shape_type == 6:
            yield from shapes(s.shapes)
        else:
            yield s


def texts(sl):
    for s in shapes(sl.shapes):
        if s.has_text_frame:
            yield s, s.text_frame.text
        if getattr(s, "has_table", False) and s.has_table:
            for r in s.table.rows:
                for c in r.cells:
                    yield s, c.text


def lone_tails(sl):
    """最後の1〜2文字だけが次の行に落ちる箇所。字幅は見積もりなので、画像で確かめる手がかりとして使う。"""
    def scan(tf, width, inset):
        for p in tf.paragraphs:
            sizes = {r.font.size.pt for r in p.runs if r.font.size}
            size = max(sizes, default=0)
            if len(sizes) != 1 or p.alignment == PP_ALIGN.CENTER and len(p.text) < 6:
                continue
            ppr = p._p.pPr
            w = (width - inset - int(ppr.get("marL", 0) if ppr is not None else 0)) / 914400
            for line in p.text.split("\v"):
                ws = wrap(line, w, size)
                if len(ws) > 1 and ws[-1] <= 1.5:
                    yield line
    for s in shapes(sl.shapes):
        if s.name == "コード":
            continue
        if s.has_text_frame and s.width and not s.is_placeholder:
            yield from scan(s.text_frame, s.width, s.text_frame.margin_left + s.text_frame.margin_right)
        elif s.has_text_frame and s.width:
            size = next((r.font.size.pt for p in s.text_frame.paragraphs for r in p.runs if r.font.size), LEAD_PT)
            for p in s.text_frame.paragraphs:
                ws = wrap(p.text, s.width / 914400, size)
                if len(ws) > 1 and ws[-1] <= 1.5:
                    yield p.text
        if getattr(s, "has_table", False) and s.has_table:
            for r in s.table.rows:
                for c, col in zip(r.cells, s.table.columns):
                    yield from scan(c.text_frame, col.width, c.margin_left + c.margin_right)


def check(path, cat, internal=False):
    prs = Presentation(path)
    F, W, story, kinds, neg, era = [], [], [], [], Counter(), Counter()
    titles = Counter()
    for i, sl in enumerate(prs.slides, 1):
        lay = sl.slide_layout.name
        t = sl.shapes.title.text_frame.text.strip() if sl.shapes.title is not None else ""
        if not t:
            F.append(f"P{i}: 見出しがない")
        body = lay not in ("表紙", "章扉")
        story.append((i, lay, re.sub(r"[\n\v]", " ", t)))
        if body:
            titles[t] += 1
        allt = " ".join(x for _, x in texts(sl))
        for s, x in texts(sl):
            if m := DUMMY.search(x):
                F.append(f"P{i}: 「{s.name}」に仮の文字「{m.group()}」が残っている")
        if re.search(r"`[^`]+`|^#+ |\]\(http", allt) and not any(s.name == "コード" for s in sl.shapes):
            W.append(f"P{i}: Markdown の記号（` # など）がそのまま表示されている")
        if "要確認" in allt:
            W.append(f"P{i}: 「要確認」が残っている。提出前に確かめる")
        for s in shapes(sl.shapes):
            if s.width is None:
                continue
            if s.left < 0 or s.top < 0 or s.left + s.width > prs.slide_width + 9525 or s.top + s.height > prs.slide_height + 9525:
                F.append(f"P{i}: 「{s.name}」がスライドの外にはみ出している")
            if s.has_text_frame:
                small = [r.font.size.pt for p in s.text_frame.paragraphs for r in p.runs if r.font.size and r.font.size.pt < FLOOR_PT]
                if small:
                    F.append(f"P{i}: 「{s.name}」の文字が {min(small):g}pt")
        W += [f"P{i}: 「{x[:12]}…{x[-6:]}」の最後の1文字だけが次の行に落ちそう。言い回しを変える" for x in lone_tails(sl)]
        chart = any(getattr(s, "has_chart", False) and s.has_chart for s in shapes(sl.shapes))
        src = any(s.name == "出典・注記" for s in sl.shapes)
        if chart and not src:
            (F if cat in ("consulting", "ir") else W).append(f"P{i}: グラフに出典がない")
        lead = body and lay == "見出し＋リード文"
        if cat == "consulting" and body and not lead and not re.search(r"目次|アジェンダ|本日", t):
            W.append(f"P{i}: リード文がない（コンサル資料の実例は9割のページに付く）")
        for sym in re.findall(r"([▲△]|(?<![\d\w.〜~])[-−](?=\d))\s*[\d]", allt):
            neg["-" if sym in "-−" else sym] += 1
        era["和暦"] += len(re.findall(r"(?:令和|平成)\s*[\d元]", allt))
        era["西暦"] += len(re.findall(r"20[0-4]\d\s*年", allt))
        kinds.append(sl.name or None if body else None)   # 作成時に「何を組んだページか」を書いてある
        for s in shapes(sl.shapes):
            if s.shape_type == 13 and not s._element.nvPicPr.cNvPr.get("descr"):
                W.append(f"P{i}: 「{s.name}」に説明（alt）がない。読み上げで伝わらない")
        main = [s for s in sl.shapes if not s.is_placeholder and s.name not in FRAME_NAMES]
        if body and main and sl.name != "message":
            used = (max(s.top + s.height for s in main) - min(s.top for s in main)) / 914400
            if used < 2.7:
                W.append(f"P{i}: 中身が紙面の半分も使っていない。隣のページとまとめるか、mix で根拠・数字・図を組み合わせる")
    F += [f"見出し「{t}」が {n} 枚で同じ" for t, n in titles.items() if n > 1 and t]
    for i in range(len(kinds) - 2 if cat != "ir" else 0):   # 決算説明ではグラフや表が続くのが普通
        if kinds[i] and kinds[i] == kinds[i + 1] == kinds[i + 2]:
            W.append(f"P{i + 1}〜{i + 3}: 同じ形のスライドが3枚続く")
    pages = [k for k in kinds if k and k not in ("agenda", "closing", "message")]
    if len(pages) >= 5 and sum("+" in k or k == "chart" for k in pages) < len(pages) / 3:
        W.append(f"1ページに1種類だけのスライドが多い（{len(pages)}枚中、組み合わせは{sum('+' in k for k in pages)}枚）。単調に見えるので mix を検討する")
    if len(neg) > 1:
        W.append(f"負数の表記が混在: {dict(neg)}")
    if min(era["和暦"], era["西暦"]) > 0:
        W.append(f"和暦と西暦が混在: {dict(era)}")
    if cat == "ir" and not internal and not any(re.search(r"将来に関する|将来の見通し|保証するものではありません", x) for sl in prs.slides for _, x in texts(sl)):
        F.append("IR資料に将来見通しの注意書きがない")
    if cat == "company" and not any("会社概要" in t for _, _, t in story):
        W.append("「会社概要」のページがない")
    return F, W, story


def main():
    a = argparse.ArgumentParser()
    a.add_argument("deck")
    a.add_argument("--category", required=True, choices=["consulting", "dev", "sales", "ir", "company"])
    a.add_argument("--internal", action="store_true", help="社内の業績報告（将来見通しの注意書きを求めない）")
    v = a.parse_args()
    F, W, story = check(v.deck, v.category, v.internal)
    print("== 見出しの通し読み ==")
    for i, lay, t in story:
        print(f"{'■' if lay == '章扉' else '　'} P{i:<2} {t}")
    print("== 検査 ==")
    for x in F:
        print("FAIL", x)
    for x in W:
        print("WARN", x)
    print(f"FAIL {len(F)} / WARN {len(W)}")
    sys.exit(1 if F else 0)


if __name__ == "__main__":
    main()
