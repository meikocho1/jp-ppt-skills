"""スライド定義(JSON) → 編集可能な .pptx

使い方: uv run --with python-pptx python build_deck.py deck.json -o deck.pptx
定義の書き方は ../references/spec.md
"""
import argparse
import json
import sys
from pathlib import Path

import base
import diagrams
import parts
from base import CW, GRAY, MX, PRESETS, SpecError, em, fit, n_lines, put, text

TYPES = {n: getattr(parts, n) for n in ("agenda", "bullets", "summary", "cards", "kpi", "compare", "table", "message", "code", "closing")}
TYPES |= {n: getattr(diagrams, n) for n in ("chart", "process", "roadmap", "arch", "tree", "matrix")}
COMMON = {"type", "title", "lead", "takeaway", "source", "notes", "section"}
FLOAT = {"cards", "kpi", "compare", "process", "closing"}   # 高さが中身で決まる部品
SCENARIO = ("audience", "decision", "conclusion")


def config(spec):
    cat = spec.get("category")
    if cat not in PRESETS:
        raise SpecError(f"category は {' / '.join(PRESETS)} のどれかです（現在: {cat}）")
    cfg = dict(PRESETS[cat], font=base.FONT)
    th = spec.get("theme", {})
    cfg["colors"] = cfg["colors"] | {k: v.lstrip("#").upper() for k, v in th.items() if k in ("main", "accent", "sub")}
    cfg["font"] = th.get("font", cfg["font"])
    return cfg


def content(prs, cfg, d, no, footer):
    where = f"{no}枚目「{d.get('title', '')[:18]}」"
    fn = TYPES.get(d.get("type"))
    if not fn:
        raise SpecError(f"{where}: type は {' / '.join(TYPES)} / section のどれかです（現在: {d.get('type')}）")
    if not d.get("title"):
        raise SpecError(f"{where}: title がありません")
    if n_lines(d["title"], CW, base.TITLE_PT) > 1:
        raise SpecError(f"{where}: 見出しが1行に入りません（全角{em(d['title']):.0f}字ぶん、上限は約35字）。補足は lead へ移してください")
    lead = d.get("lead")
    s = prs.slides.add_slide(base.layout(prs, base.BODY if lead else base.TITLE_ONLY))
    s.shapes.title.text = d["title"]
    top, bottom = 1.25, 6.7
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


def build(spec, out):
    cfg, meta, sc = config(spec), spec.get("meta", {}), spec.get("scenario", {})
    if not meta.get("title"):
        raise SpecError("meta.title がありません")
    miss = [k for k in SCENARIO if not sc.get(k)]
    if miss:
        raise SpecError(f"scenario の {', '.join(miss)} がありません。誰に・何を決めてもらい・何を伝えるかを先に決めてください")
    prs = base.new_deck(cfg)
    errs, sec = [], 0
    cv = parts.cover(prs, cfg, meta)
    cv.notes_slide.notes_text_frame.text = "\n".join(
        [f"聞き手: {sc['audience']}", f"決めてもらうこと: {sc['decision']}", f"結論: {sc['conclusion']}"])
    for i, d in enumerate(spec["slides"], 2):
        try:
            if d.get("type") == "section":
                sec += 1
                parts.section(prs, cfg, d, d.get("no", sec))
            else:
                content(prs, cfg, d, i, meta.get("footer"))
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
        n = build(json.loads(v.spec.read_text(encoding="utf-8")), v.out)
    except json.JSONDecodeError as e:
        sys.exit(f"JSON の書式エラー: {e}")
    except SpecError as e:
        sys.exit(f"作成できませんでした:\n{e}")
    print(f"{v.out} を作成しました（{n}枚）")


if __name__ == "__main__":
    main()
