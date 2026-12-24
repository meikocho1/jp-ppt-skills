"""回帰チェック: uv run --with python-pptx python test_deck.py

守りたいこと: 見本がすべて FAIL なしで作れる／あふれる文・合わない数字を黙って通さない。
"""
import copy
import json
import tempfile
from pathlib import Path

from PIL import Image, PngImagePlugin
from pptx import Presentation

from base import CW, SpecError, n_lines
from build_deck import build
from check_deck import check
from frames import load_image

SKILLS = Path(__file__).resolve().parents[2]
TMP = Path(tempfile.mkdtemp())


def load(cat):
    p = SKILLS / f"jp-ppt-{cat}" / "example.json"
    s = json.loads(p.read_text(encoding="utf-8"))
    s["meta"]["logo"] = str((p.parent / s["meta"]["logo"]).resolve())
    return s


def rejects(spec, word):
    try:
        build(spec, TMP / "x.pptx", TMP)
    except SpecError as e:
        assert word in str(e), f"想定と違う理由: {e}"
        return
    raise AssertionError(f"「{word}」で止まるはずが作成できてしまった")


def with_slide(slide):
    s = copy.deepcopy(load("consulting"))
    s["slides"] = [slide]
    return s


for cat in ("consulting", "dev", "sales", "ir", "company"):
    out = TMP / f"{cat}.pptx"
    n = build(load(cat), out)
    fails, _, story = check(out, cat)
    assert not fails, (cat, fails)
    assert n == len(story) == len(load(cat)["slides"]) + 1

# 編集できる形で出ているか（グラフと表が画像になっていない）
kinds = [s for sl in Presentation(TMP / "ir.pptx").slides for s in sl.shapes]
assert sum(getattr(s, "has_chart", False) for s in kinds) >= 5 and sum(getattr(s, "has_table", False) for s in kinds) == 1

rejects(with_slide(dict(type="bullets", title="長文", items=["あ" * 3000])), "枠に入りません")
rejects(with_slide(dict(type="bullets", title="長" * 40, items=["あ"])), "1行に入りません")
rejects(with_slide(dict(type="chart", title="増減", chart=dict(kind="waterfall", items=[
    dict(name="前期", value=10, total=True), dict(name="増", value=5), dict(name="当期", value=16, total=True)]))), "合いません")
rejects(with_slide(dict(type="arch", title="構成", layers=[dict(label="A", nodes=["a"])], links=[["a", "無い箱"]])), "図にありません")
rejects(with_slide(dict(type="chart", title="増減", chart=dict(kind="waterfall", items=[
    dict(name="前期", value=10, total=True), dict(name="減", value=-10), dict(name="当期", value=99, total=True)]))), "合いません")
rejects(with_slide(dict(type="table", title="比較", header=["A", "B"], rows=[["甲", "乙"]], widths=[0, 0])), "widths")

# 棒グラフの軸が0から始まる（途中からだと伸びが誇張される）／コードの ** が消えない
bar = next(s for sl in Presentation(TMP / "ir.pptx").slides for s in sl.shapes if s.name == "売上高" and s.has_chart)
assert bar.chart.value_axis.minimum_scale == 0
build(with_slide(dict(type="code", title="例", code="z = x**2 + y**2")), TMP / "c.pptx")
assert any(s.has_text_frame and s.text_frame.text == "z = x**2 + y**2" for s in Presentation(TMP / "c.pptx").slides[1].shapes)
no_scenario = load("consulting")
no_scenario["scenario"].pop("decision")
rejects(no_scenario, "decision")

# 狭い枠の行数: 割り算では2行に見えるが、「）」は行頭に来られず3行になる
assert n_lines("あああああいいいい）", 5.2 * 10 / 72, 10) == 2 and n_lines("ああああああああああ）", 5.2 * 10 / 72, 10) == 3
assert n_lines("版はpg-poolです", 5.5 * 10 / 72, 10) == 3   # 英単語は途中で折れない

# 検査側: 普通の文の「ここに」は仮の文字ではない
ok = with_slide(dict(type="summary", title="例", lead="返却をここに集約する", rows=[dict(label="a", text="b"), dict(label="c", text="ここに文章を入力")]))
build(ok, TMP / "d.pptx")
assert len([f for f in check(TMP / "d.pptx", "consulting")[0] if "仮の文字" in f]) == 1

# 検査側: 最後の1文字だけが次の行に落ちたら知らせる
lone = with_slide(dict(type="cards", title="例", lead="例", cards=[dict(title="a", text="あ" * n) for n in (4, 4)]))
build(lone, TMP / "l.pptx")
assert not any("だけが次の行" in w for w in check(TMP / "l.pptx", "consulting")[1])
lone["slides"][0]["lead"] = "あ" * (int(CW * 72 / 16 * 0.98) + 1)
build(lone, TMP / "l.pptx")
assert any("だけが次の行" in w for w in check(TMP / "l.pptx", "consulting")[1])

# 検査側: IR の注意書きを消したら FAIL になる
ir = load("ir")
ir["slides"].pop()
build(ir, TMP / "ir2.pptx")
assert any("将来見通し" in f for f in check(TMP / "ir2.pptx", "ir")[0])
# 色・画像: 読めない配色や、入れられない画像を黙って通さない
def themed(**th):
    return with_slide(dict(type="summary", title="例", rows=[dict(label="a", text="b")])) | {"theme": th}

rejects(themed(main="FFD400"), "明るすぎて")
rejects(themed(main="blue"), "6桁")
rejects(themed(frame="nai"), "theme.frame")
rejects(with_slide(dict(type="image", title="例", src="nai.png")), "見つかりません")
(TMP / "logo.svg").write_text("<svg/>")
rejects(with_slide(dict(type="image", title="例", src="logo.svg")), "SVG")
rejects(with_slide(dict(type="cards", title="例", cards=[dict(title="a", icon="無い絵"), dict(title="b")])), "アイコン")

# 写真は縦横比を保って切り抜き、撮影場所などの情報を残さない
im = Image.new("RGB", (900, 600), "#5588AA")
exif = im.getexif()
exif[0x010E] = "HIMITSU"
im.save(TMP / "photo.jpg", exif=exif)
build(with_slide(dict(type="mix", title="例", blocks=[dict(type="image", src="photo.jpg", alt="職場"), dict(type="points", items=[dict(title="a"), dict(title="b")])])),
      TMP / "p.pptx", TMP)
pic = next(s for s in Presentation(TMP / "p.pptx").slides[1].shapes if s.shape_type == 13)
shown = 900 * (1 - pic.crop_left - pic.crop_right) / (600 * (1 - pic.crop_top - pic.crop_bottom))
assert abs(shown - pic.width / pic.height) < 0.01 and b"HIMITSU" not in pic.image.blob

# EXIF 以外の入れ物（コメント、XMP、PNG の文字情報）に残った情報も、資料に持ち込まない
mark, info = "HIMITSU", PngImagePlugin.PngInfo()
info.add_text("Comment", mark)
info.add_itxt("XML:com.adobe.xmp", mark)
im.save(TMP / "comment.jpg", comment=mark.encode())
im.save(TMP / "xmp.jpg", xmp=mark.encode())
im.convert("RGBA").save(TMP / "text.png", pnginfo=info, exif=exif)
im.convert("P").save(TMP / "palette.png", pnginfo=info, exif=exif)
for f in ("comment.jpg", "xmp.jpg", "text.png", "palette.png"):
    assert mark.encode() in (TMP / f).read_bytes(), f"{f}: 検査用の画像に印が入っていない"
    assert mark.encode() not in load_image({"dir": TMP}, f, "検査")[0].getvalue(), f"{f}: 画像の付帯情報が残っている"

# 組み合わせた部品が、互いの枠にはみ出さない
grid = with_slide(dict(type="mix", title="例", blocks=[dict(type="kpi", items=[dict(label="a", value="1234567", unit="億円")]), dict(type="callout", text="文", sub="補足")]))
build(grid, TMP / "g.pptx")
sh = {s.name: s for s in Presentation(TMP / "g.pptx").slides[1].shapes}
assert sh["指標1の値"].left + sh["指標1の値"].width < sh["囲み"].left
rejects(with_slide(dict(type="mix", title="例", blocks=[dict(type="callout", text="a")])), "2〜4 個")
print("OK")
