"""目視確認用の画像を作る。LibreOffice (soffice) と pdftoppm が必要。

使い方: uv run --with python-pptx python preview.py deck.pptx -o 出力フォルダ
この PC に指定フォントが無いと別の字幅で描かれるため、確認用の複製だけ手元の和文フォントへ差し替える。
元の .pptx は変更しない。
"""
import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

MAC_FONTS = """<?xml version="1.0"?><!DOCTYPE fontconfig SYSTEM "fonts.dtd"><fontconfig>
<dir>/System/Library/Fonts</dir><dir>/System/Library/AssetsV2</dir><dir>/Library/Fonts</dir><dir>~/Library/Fonts</dir>
<cachedir>{0}/fc</cachedir></fontconfig>"""
CANDIDATES = ["Meiryo", "Yu Gothic", "Hiragino Sans", "BIZ UDPGothic", "Noto Sans CJK JP", "Noto Sans JP", "BIZ UDGothic"]


def main():
    a = argparse.ArgumentParser()
    a.add_argument("deck", type=Path)
    a.add_argument("-o", "--out", type=Path, required=True)
    a.add_argument("--dpi", default="80")
    v = a.parse_args()
    for t in ("soffice", "pdftoppm"):
        if not shutil.which(t):
            sys.exit(f"{t} が見つかりません。目視確認は PowerPoint で行ってください")
    fams = subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True).stdout if shutil.which("fc-list") else ""
    have = {x.strip() for l in fams.splitlines() for x in l.split(",")}
    sub = next((c for c in CANDIDATES if c in have), None)
    v.out.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td) / "preview.pptx"
        with zipfile.ZipFile(v.deck) as zi, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
            for n in zi.namelist():
                b = zi.read(n)
                if sub and "theme" in n and n.endswith(".xml"):
                    b = b.replace(b'typeface="Meiryo"', f'typeface="{sub}"'.encode())
                zo.writestr(n, b)
        env = dict(os.environ)
        if sys.platform == "darwin" and "FONTCONFIG_FILE" not in env:
            # macOS のヘッドレス LibreOffice は既定では和文フォントを見つけられず、文字が消える
            conf = Path(td) / "fonts.conf"
            conf.write_text(MAC_FONTS.format(td))
            env["FONTCONFIG_FILE"] = str(conf)
        r = subprocess.run(["soffice", f"-env:UserInstallation=file://{td}/lo", "--headless", "--convert-to", "pdf", "--outdir", td, str(tmp)],
                           capture_output=True, text=True, timeout=150, env=env)
        pdf = Path(td) / "preview.pdf"
        if not pdf.exists():
            sys.exit(f"PDF に変換できませんでした: {r.stderr[-400:]}")
        name = f"{v.deck.stem}-p"
        subprocess.run(["pdftoppm", "-png", "-r", v.dpi, str(pdf), str(Path(td) / name)], check=True)
        # 前回より枚数が減ったときに古い画像が残らないよう消す。同じ資料の画像だけを対象にする
        for old in v.out.iterdir():
            if re.fullmatch(re.escape(name) + r"-\d+\.png", old.name):
                old.unlink()
        done = sorted(shutil.move(str(p), str(v.out / p.name)) for p in Path(td).glob("*.png"))
    if sub != "Meiryo":
        print(f"注意: Meiryo が無いため {sub or '既定フォント'} で描画。字幅は近似です")
    print(*done, sep="\n")


if __name__ == "__main__":
    main()
