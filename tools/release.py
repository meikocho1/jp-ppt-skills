"""新しい版を出す前の準備。検査・見本・zip・版番号をそろえ、最後に公開のコマンドを表示する（公開そのものは人が確認してから）。

使い方: 1. CHANGELOG.md に「## X.Y.Z - 日付」の節を書く
        2. uv run --with python-pptx python tools/release.py X.Y.Z
"""
import os
import re
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from tempfile import TemporaryDirectory

from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / ".claude/skills"
S = SRC / "jp-ppt/scripts"
CATS = ("consulting", "dev", "sales", "ir", "company")
ENV = os.environ | {"PYTHONDONTWRITEBYTECODE": "1"}


def run(*a):
    r = subprocess.run([sys.executable, *map(str, a)], capture_output=True, text=True, env=ENV)
    if r.returncode:
        sys.exit(f"止まりました: {a[0]}\n{r.stdout}{r.stderr}")
    return r.stdout


def sample(c):
    deck = ROOT / f"samples/{c}.pptx"
    run(S / "build_deck.py", SRC / f"jp-ppt-{c}/example.json", "-o", deck)
    res = run(S / "check_deck.py", deck, "--category", c).strip().splitlines()[-1]
    with TemporaryDirectory() as t:
        run(S / "preview.py", deck, "-o", t)
        ims = [Image.open(p).convert("RGB").resize((800, 450), Image.LANCZOS) for p in sorted(Path(t).glob("*.png"))]
    w = Image.new("RGB", (3 * 814 + 14, -(-len(ims) // 3) * 464 + 14), "#8a8f98")
    for i, x in enumerate(ims):
        w.paste(x, (14 + i % 3 * 814, 14 + i // 3 * 464))
    w.save(ROOT / f"samples/images/{c}.jpg", quality=88)
    return f"  {c}: {len(ims)}枚、{res}"


def main():
    v = sys.argv[1] if len(sys.argv) == 2 else ""
    if not re.fullmatch(r"\d+\.\d+\.\d+", v):
        sys.exit("版番号を X.Y.Z で指定してください")
    if f"## {v} - " not in (ROOT / "CHANGELOG.md").read_text(encoding="utf-8"):
        sys.exit(f"CHANGELOG.md に「## {v} - 日付」の節がありません。先に変更内容を書いてください")
    if subprocess.run(["git", "-C", ROOT, "rev-parse", "-q", "--verify", f"refs/tags/v{v}"], capture_output=True).returncode == 0:
        sys.exit(f"v{v} は公開済みです。番号を上げてください")
    (ROOT / "VERSION").write_text(v + "\n", encoding="utf-8")
    for p in SRC.glob("jp-ppt*/SKILL.md"):
        t = re.sub(r"\nmetadata:\n  version: .*", "", p.read_text(encoding="utf-8"), count=1)
        p.write_text(re.sub(r"\n---\n", f'\nmetadata:\n  version: "{v}"\n---\n', t, count=1), encoding="utf-8")
    with ThreadPoolExecutor(6) as ex:
        test = ex.submit(run, S / "test_deck.py")
        for line in ex.map(sample, CATS):
            print(line)
        print("  回帰テスト:", test.result().strip())
    print(" ", run(ROOT / "tools/build_dist.py").strip())
    print(f"""準備ができました。差分を確かめ、公開してよいかを確認してから実行します:
  git add -A && git commit -m "release: v{v}" && git tag -a v{v} -m "v{v}"
  git push origin main --follow-tags
  gh release create v{v} dist/jp-ppt.zip --title v{v} --notes-file <CHANGELOG の該当部分>""")


if __name__ == "__main__":
    main()
