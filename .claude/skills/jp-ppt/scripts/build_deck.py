"""スライド定義(JSON) → 編集可能な .pptx

使い方: uv run --with python-pptx python build_deck.py deck.json -o deck.pptx
定義の書き方は ../references/spec.md
"""
import argparse
import json
import sys
from pathlib import Path

import base
import blocks
import diagrams
import frames
import parts
from base import CW, GRAY, MX, PRESETS, SpecError, em, fit, n_lines, put, text

TYPES = {n: getattr(parts, n) for n in ("agenda", "bullets", "summary", "compare", "table", "message", "code", "closing")}
TYPES |= {n: getattr(diagrams, n) for n in ("chart", "process", "roadmap", "arch", "tree", "matrix")}
TYPES |= {n: getattr(blocks, n) for n in ("cards", "kpi", "points", "image", "callout")}

FLOAT = {"cards", "kpi", "compare", "process", "closing"}   # 高さが中身で決まる部品
SCENARIO = ("audience", "decision", "conclusion")


def config(spec, folder=Path(".")):
    cat = spec.get("category")
    if cat not in PRESETS:
        raise SpecError(f"category は {' / '.join(PRESETS)} のどれかです（現在: {cat}）")
    cfg = dict(PRESETS[cat], font=base.FONT)
    th = spec.get("theme", {})
    cfg["colors"] = cfg["colors"] | {k: base.brand_color(k, v) for k, v in th.items() if k in ("main", "accent", "sub")}
    if th.get("main") and not th.get("sub"):      # 会社の色だけ変えたとき、既定の補助色と混ざらないようにする
        cfg["colors"]["sub"] = base.darken(base.mix(cfg["colors"]["main"], 0.25))
    cfg["font"] = th.get("font", cfg["font"])
    if th.get("frame"):
        if th["frame"] not in frames.FRAMES:
            raise SpecError(f"theme.frame は {' / '.join(frames.FRAMES)} のどれかです（現在: {th['frame']}）")
        cfg["frame"] = th["frame"]
    cfg["dir"] = folder
    logo = spec.get("meta", {}).get("logo")
    cfg["logo"] = frames.load_image(cfg, logo, "meta.logo") if logo else None
    cfg["tw"] = CW - (min(frames.LOGO_W, frames.LOGO_H * cfg["logo"][1]) + 0.3 if logo else 0)
    return cfg

def mix(c, d):
    """1ページに複数の部品を組む。blocks: [部品…]、dir: cols（横）/ rows（縦）、ratio: 幅か高さの比"""
    bs, g = d.get("blocks") or [], 0.3
    rows = d.get("dir", "cols") == "rows"
    if not 2 <= len(bs) <= 4:
        raise SpecError(f"{c.where}: mix の blocks は 2〜4 個です（現在 {len(bs)}）")
    ra = d.get("ratio") or [1] * len(bs)
    if len(ra) != len(bs) or not all(isinstance(x, (int, float)) and x > 0 for x in ra):
        raise SpecError(f"{c.where}: ratio は blocks と同じ数だけ、0より大きい数で書いてください")
    room = (c.h if rows else c.w) - g * (len(bs) - 1)
    at = c.top if rows else c.x
    for b, r in zip(bs, ra):
        k = b.get("type")
        if k not in MIXABLE:
            raise SpecError(f"{c.where}: 組み合わせに使えるのは {' / '.join(MIXABLE)} です（現在: {k}）")
        size = room * r / sum(ra)
        q = parts.Ctx(c.s, c.cfg, f"{c.where}の{k}", at if rows else c.top, at + size if rows else c.bottom,
                      c.x if rows else at, c.w if rows else size, True)
        q.body = max(c.cfg["floor"], c.body - (1 if len(bs) > 2 or c.fill else 0))
        if b.get("heading"):
            blocks.heading(q, b["heading"])
        TYPES[k](q, b)
        at += size + g

TYPES["mix"] = mix
MIXABLE = [k for k in TYPES if k not in ("agenda", "message", "closing", "roadmap", "arch", "code")]

def shape_of(d):
    """何を組んだページか。検査で「同じ形が続く」を見つけるのに使う。"""
    return "+".join(shape_of(b) for b in d["blocks"]) if d.get("type") == "mix" else str(d.get("type"))


def content(prs, cfg, d, no, footer, chapter=None):
    where = f"{no}枚目「{d.get('title', '')[:18]}」"
    fn = TYPES.get(d.get("type"))
    if not fn:
        raise SpecError(f"{where}: type は {' / '.join(TYPES)} / section のどれかです（現在: {d.get('type')}）")
    if not d.get("title"):
        raise SpecError(f"{where}: title がありません")
    if n_lines(d["title"], cfg["tw"], base.TITLE_PT) > 1:
        raise SpecError(f"{where}: 見出しが1行に入りません（全角{em(d['title']):.0f}字ぶん、上限は約{int(cfg["tw"] * 72 / base.TITLE_PT)}字）。補足は lead へ移してください")
    lead = d.get("lead")
    s = prs.slides.add_slide(base.layout(prs, base.BODY if lead else base.TITLE_ONLY))
    s.shapes.title.text = d["title"]
    top, bottom = 1.4, 6.7
    if lead:
        if n_lines(lead, CW, cfg["lead"]) > 2:
            raise SpecError(f"{where}: lead が2行を超えます（約{int(CW * 72 / cfg['lead'] * 2)}字まで）")
        p = s.placeholders[1].text_frame.paragraphs[0]
        base.runs(p, lead, cfg["lead"], em_col=base.ACC)
        top = 1.95
    if d.get("takeaway"):
        b = base.box(s, MX, bottom - 0.55, CW, 0.55, base.MAIN, name="このページの結論")
        put(b, d["takeaway"], fit([d["takeaway"]], CW - 0.4, 0.5, cfg["body"] + 2, cfg["floor"], where), col=base.WHITE, bold=True,
            align=parts.CENTER, anchor=parts.MID, em_col=base.WHITE)
        bottom -= 0.75
    if d.get("source"):
        text(s, MX, 6.78, CW - 1.2, 0.28, d["source"], fit([d["source"]], CW - 1.2, 0.28, 10, 8.5, where + "の出典"), col=GRAY, name="出典・注記")
    if footer:
        text(s, MX, 7.1, 9, 0.22, footer, 9, col=GRAY, name="フッター")
    kick = d.get("kicker", chapter)
    if kick:
        w = min(6, em(kick) * 10.5 / 72 + 0.3)
        if cfg["frame"] == "pill":
            put(frames.round_box(s, MX, 0.16, w, 0.25, base.SUB, r=0.12, name="章の表示"), kick, 10.5, col=base.WHITE, bold=True, align=parts.CENTER, anchor=parts.MID)
        else:
            text(s, MX, 0.17, w, 0.24, kick, 10.5, col=base.SUB, bold=True, anchor=parts.MID, name="章の表示")
    s._element.cSld.set("name", shape_of(d))
    before = len(s.shapes)
    fn(parts.Ctx(s, cfg, where, top, bottom), d)
    if d["type"] in FLOAT and not (d["type"] == "closing" and d.get("actions")):
        new = list(s.shapes)[before:]
        slack = base.Inches(bottom) - max(x.top + x.height for x in new)
        for x in new:                             # 中身が少ないとき、上に張り付いて下半分が空くのを防ぐ
            x.top += int(max(0, slack) * 0.45)
    if d.get("notes"):
        s.notes_slide.notes_text_frame.text = d["notes"]
    base.page_number(s)
    return s


def build(spec, out, folder=Path(".")):
    cfg, meta, sc = config(spec, folder), spec.get("meta", {}), spec.get("scenario", {})
    if not meta.get("title"):
        raise SpecError("meta.title がありません")
    miss = [k for k in SCENARIO if not sc.get(k)]
    if miss:
        raise SpecError(f"scenario の {', '.join(miss)} がありません。誰に・何を決めてもらい・何を伝えるかを先に決めてください")
    prs = base.new_deck(cfg)
    frames.apply(prs, cfg, cfg["logo"])
    errs, sec, chapter = [], 0, None
    cv = parts.cover(prs, cfg, meta)
    cv.notes_slide.notes_text_frame.text = "\n".join(
        [f"聞き手: {sc['audience']}", f"決めてもらうこと: {sc['decision']}", f"結論: {sc['conclusion']}"])
    for i, d in enumerate(spec["slides"], 2):
        try:
            if d.get("type") == "section":
                sec += 1
                chapter = f"{d.get('no', sec)}　{d.get('title', '')}"
                parts.section(prs, cfg, d, d.get("no", sec))
            else:
                content(prs, cfg, d, i, meta.get("footer"), chapter)
        except SpecError as e:            # 1枚ずつ止めず、直す箇所をまとめて返す
            errs.append(str(e))
        except (KeyError, TypeError, IndexError, ValueError, ZeroDivisionError, AttributeError) as e:
            errs.append(f"{i}枚目「{d.get('title', '')[:18]}」: 定義の形が違います（{type(e).__name__}: {e}）。references/spec.md を確認してください")
    if errs:
        raise SpecError("\n".join(errs))
    prs.core_properties.title = meta["title"]
    prs.core_properties.author = meta.get("author", "")
    prs.save(out)
    return len(prs.slides)


def main():
    a = argparse.ArgumentParser()
    a.add_argument("spec", type=Path)
    a.add_argument("-o", "--out", type=Path, required=True)
    v = a.parse_args()
    try:
        n = build(json.loads(v.spec.read_text(encoding="utf-8")), v.out, v.spec.resolve().parent)
    except json.JSONDecodeError as e:
        sys.exit(f"JSON の書式エラー: {e}")
    except SpecError as e:
        sys.exit(f"作成できませんでした:\n{e}")
    print(f"{v.out} を作成しました（{n}枚）")


if __name__ == "__main__":
    main()
