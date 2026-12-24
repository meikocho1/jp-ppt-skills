"""README の画像を作る。見本の画像（samples/images）から切り出すので、見本を変えたら作り直す。

使い方: uv run --with pillow python tools/build_readme.py   （Google Chrome が必要）
"""
import subprocess
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from tempfile import TemporaryDirectory

from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs/readme"
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
# 用途: (手前に出すページ, 奥のページ)
TILES = {"consulting": (5, 1), "dev": (5, 1), "sales": (3, 1), "ir": (3, 1), "company": (4, 1)}
HERO = [("ir", 3), ("sales", 2), ("consulting", 9), ("company", 4), ("consulting", 5), ("dev", 5)]

CSS = """
*{margin:0;box-sizing:border-box}
body{font-family:"Hiragino Kaku Gothic ProN";color:#1B1B1F;font-feature-settings:"palt";overflow:hidden}
.big{font-family:"Hiragino Kaku Gothic Std";font-weight:800}
.page{position:absolute;background-size:cover;box-shadow:0 2px 5px #0003,0 14px 34px #0004}
.sel{position:relative;border:2px solid currentColor}
.sel i{position:absolute;width:13px;height:13px;border:2px solid #D63F1B;background:#fff;border-radius:50%}
"""
HANDLES = "".join(f'<i style="left:calc({x}% - 7px);top:calc({y}% - 7px)"></i>'
                  for x in (0, 50, 100) for y in (0, 50, 100) if (x, y) != (50, 50))


def cell(tmp, cat, n):
    """見本の一覧画像（3列、1枚 800x450）から n 枚目を切り出す。"""
    p = tmp / f"{cat}{n}.png"
    if not p.exists():
        x, y = 14 + (n - 1) % 3 * 814, 14 + (n - 1) // 3 * 464
        Image.open(ROOT / f"samples/images/{cat}.jpg").crop((x, y, x + 800, y + 450)).save(p)
    return p.as_uri()


def page(src, x, y, w):
    return f'<div class="page" style="left:{x}px;top:{y}px;width:{w}px;height:{w * 9 // 16}px;background-image:url({src})"></div>'


def hero(tmp):
    pages = "".join(page(cell(tmp, c, n), 650 + i % 2 * 372, -46 + i // 2 * 218 + i % 2 * 74, 352) for i, (c, n) in enumerate(HERO))
    return 1280, 600, f"""<body style="background:#D63F1B;color:#fff">{pages}
<div style="position:absolute;left:64px;top:76px;font-size:25px;font-weight:600">jp-ppt-skills</div>
<div class="sel big" style="position:absolute;left:50px;top:158px;padding:22px 14px 20px;font-size:62px;line-height:1.3;white-space:nowrap">メモを渡すと、<br>編集できる<br>パワポになる。{HANDLES}</div>
<div style="position:absolute;left:64px;top:480px;font-size:24px;line-height:1.7;font-weight:600">日本企業の資料の型で作る、AI 用スキル集<br>Claude・Codex・Gemini 共通の形式</div>"""


def steps(tmp):
    src = (OUT / "src").as_uri()
    head = lambda n, t: f'<div style="display:flex;align-items:center;gap:14px;font-size:30px" class="big"><span style="font-size:46px;color:#D63F1B">{n}</span>{t}</div>'
    memo = "".join(f"<p style='margin-bottom:9px'>{t}</p>" for t in (
        "新サービス「まとめて点検」の紹介。", "相手は飲食チェーンの店舗運営の責任者。", "厨房の設備点検を1回の訪問でまとめてやる。",
        "今は業者が3社ばらばらで、店長が日程調整に月4時間かけている。", "料金は1店舗 月18,000円。10店舗以上は15,000円。…"))
    ask = "".join(f'<div style="display:flex;justify-content:space-between;padding:13px 0;border-bottom:1px solid #D5D7DC"><b>{a}</b><span>{b}</span></div>'
                  for a, b in (("ロゴ", "logo.png"), ("会社の色", "ロゴに合わせる"), ("雰囲気", "おまかせ"), ("写真", "なし")))
    return 1280, 470, f"""<body style="background:#F1F2F4">
<div style="position:absolute;left:48px;top:34px;width:330px">{head(1, "メモを渡す")}
<div style="margin-top:18px;background:#fff;padding:24px 22px;height:300px;font-size:17px;line-height:1.5">{memo}</div></div>
<div style="position:absolute;left:418px;top:34px;width:310px">{head(2, "1回だけ答える")}
<div style="margin-top:18px;background:#fff;padding:12px 22px;height:300px;font-size:20px;line-height:1.7">{ask}
<div style="margin-top:14px;font-size:18px;line-height:1.5">「おまかせ」だけでも進みます</div></div></div>
<div style="position:absolute;left:768px;top:34px">{head(3, "パワポを受け取る")}</div>
{page(src + "/result1.jpg", 912, 112, 320)}{page(src + "/result2.jpg", 768, 176, 420)}"""


def tile(tmp, cat):
    front, back = TILES[cat]
    return 640, 360, f'<body style="background:#E3E5E9">{page(cell(tmp, cat, back), 300, 26, 314)}{page(cell(tmp, cat, front), 26, 74, 462)}'


def shoot(tmp, name, spec):
    w, h, body = spec
    html, png = tmp / f"{name}.html", tmp / f"{name}_shot.png"
    html.write_text(f'<!doctype html><meta charset="utf-8"><style>{CSS}</style>{body}', encoding="utf-8")
    subprocess.run([CHROME, "--headless=new", f"--user-data-dir={tmp}/chrome_{name}", "--hide-scrollbars", "--force-device-scale-factor=2",
                    f"--window-size={w},{h}", f"--screenshot={png}", html.as_uri()], check=True, capture_output=True, timeout=50)
    im = Image.open(png).convert("RGB")
    if im.size != (w * 2, h * 2):
        raise SystemExit(f"{name}: 画像の大きさが違います {im.size}")
    im.save(OUT / f"{name}.jpg", quality=88, optimize=True)
    return f"{name}.jpg {im.size} {(OUT / f'{name}.jpg').stat().st_size // 1024}KB"


def main():
    with TemporaryDirectory(ignore_cleanup_errors=True) as t:
        tmp = Path(t)
        jobs = {"hero": hero(tmp), "steps": steps(tmp)} | {c: tile(tmp, c) for c in TILES}
        with ThreadPoolExecutor(3) as ex:
            for line in ex.map(lambda j: shoot(tmp, *j), jobs.items()):
                print(line)


if __name__ == "__main__":
    main()
