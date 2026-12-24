"""ロゴ画像から、資料に使える色の候補を出す。

使い方: uv run --with python-pptx python brand.py logo.png
白文字を載せても読める濃さに直した値を、そのまま theme に書ける形で表示する。
"""
import colorsys
import json
import sys
from pathlib import Path

from PIL import Image

from base import PRESETS, SpecError, contrast, darken
from frames import load_image


def palette(path):
    data, _ = load_image({"dir": Path(".")}, path, "ロゴ")
    im = Image.open(data).convert("RGBA")
    im.thumbnail((200, 200))
    raw = im.tobytes()
    px = [tuple(raw[i:i + 3]) for i in range(0, len(raw), 4) if raw[i + 3] > 128]
    hues = {}
    for p in px:
        h, s, v = colorsys.rgb_to_hsv(*(x / 255 for x in p))
        if s > 0.25 and v > 0.15:                 # 白・黒・灰は会社の色として扱わない
            hues.setdefault(round(h * 12) % 12, []).append(p)
    top = sorted(hues.values(), key=len, reverse=True)
    return ["".join(f"{sorted(c)[len(c) // 2]:02X}" for c in zip(*g)) for g in top if len(g) > len(px) * 0.02]


def main():
    try:
        cols = palette(sys.argv[1])
    except SpecError as e:
        sys.exit(str(e))
    if not cols:
        sys.exit("ロゴに色味がありません（白黒）。使いたい色を利用者に聞くか、用途の既定の色を使ってください")
    main_ = darken(cols[0])
    th = {"main": main_, "accent": darken(cols[1]) if len(cols) > 1 else PRESETS["consulting"]["colors"]["accent"]}
    print("ロゴの色:", "、".join(f"{c}（白文字{'可' if contrast(c) >= 4.5 else '不可→' + darken(c)}）" for c in cols[:4]))
    print("theme の案:", json.dumps(th, ensure_ascii=False))
    if len(cols) == 1:
        print("強調色はロゴに無いため既定の色です。主色と近すぎるときは変えてください")


if __name__ == "__main__":
    main()
