"""ChatGPT・Gemini の Web 版に登録するための、1本にまとめたスキルを作る。

Web 版はスキルを1つずつ登録するので、隣のフォルダを参照できない。用途別スキルをメインの中へ入れて参照を書き換える。
使い方: python tools/build_dist.py  →  dist/jp-ppt.zip
"""
import re
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
VERSION = (ROOT / "VERSION").read_text(encoding="utf-8").strip()
SRC = ROOT / ".claude/skills"
CATS = ("consulting", "dev", "sales", "ir", "company")


def body(p):
    return re.sub(r"\A---\n.*?\n---\n+", "", p.read_text(encoding="utf-8"), flags=re.S)


def relink(t):
    for c in CATS:
        t = t.replace(f"../jp-ppt-{c}/SKILL.md", f"references/{c}.md")
    return t


def main():
    files = {}
    main_md = relink((SRC / "jp-ppt/SKILL.md").read_text(encoding="utf-8"))
    main_md = main_md.replace("用途がはっきりしていれば jp-ppt-consulting / -dev / -sales / -ir / -company を直接使ってよい。", "")
    main_md = main_md.replace("各用途の `example.json`", "`examples/<用途>.json`")
    files["SKILL.md"] = main_md
    for p in sorted((SRC / "jp-ppt").rglob("*")):
        if p.is_file() and p.suffix in (".py", ".md", ".csv", ".json", ".txt", ".png") and p.name not in ("SKILL.md", "test_deck.py"):
            files[p.relative_to(SRC / "jp-ppt").as_posix()] = p.read_bytes() if p.suffix == ".png" else p.read_text(encoding="utf-8")
    for c in CATS:
        t = body(SRC / f"jp-ppt-{c}/SKILL.md")
        t = t.replace("../jp-ppt/SKILL.md", "SKILL.md").replace("`example.json`", f"`examples/{c}.json`")
        files[f"references/{c}.md"] = re.sub(r"jp-ppt-(consulting|dev|sales|ir|company)\b", r"references/\1.md", t)
        files[f"examples/{c}.json"] = (SRC / f"jp-ppt-{c}/example.json").read_text(encoding="utf-8").replace("../jp-ppt/assets/", "../assets/")
    files["SKILL.md"] = files["SKILL.md"].replace("- `scripts/test_deck.py` スクリプトを直した後の回帰チェック\n", "")
    left = [n for n, t in files.items() if n.endswith(".md") and re.search(r"\.\./|jp-ppt-(?:consulting|dev|sales|ir|company)", t)]
    if left:
        raise SystemExit(f"外のフォルダへの参照が残っています: {left}")
    files["VERSION"] = VERSION + "\n"
    out = ROOT / "dist/jp-ppt.zip"
    out.parent.mkdir(exist_ok=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n, t in sorted(files.items()):
            z.writestr(zipfile.ZipInfo(n, (2026, 1, 1, 0, 0, 0)), t, zipfile.ZIP_DEFLATED)
    print(f"{out.relative_to(ROOT)}（{len(files)}ファイル、{out.stat().st_size // 1024}KB）")


if __name__ == "__main__":
    main()
