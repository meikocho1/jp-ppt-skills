"""Bootstrap Icons（MIT）の SVG を、PowerPoint の図形にできる座標データへ変換する。

使い方: npm pack bootstrap-icons@1 を展開し、python tools/build_icons.py <package/icons のパス>
出力: .claude/skills/jp-ppt/assets/icons.json（1600×1600 の座標。M/L/C/Z だけ）
"""
import json
import math
import re
import sys
from pathlib import Path

OUT = Path(__file__).resolve().parents[1] / ".claude/skills/jp-ppt/assets/icons.json"
# スキルで使う名前（日本語でも指定できる）→ Bootstrap Icons の名前
NAMES = {
    "人": "person-fill", "チーム": "people-fill", "役員": "person-badge-fill", "会社": "building-fill", "工場": "buildings-fill", "店舗": "shop",
    "お金": "cash-coin", "円": "currency-yen", "財布": "wallet-fill", "上昇": "graph-up-arrow", "下降": "graph-down-arrow", "グラフ": "bar-chart-fill",
    "円グラフ": "pie-chart-fill", "時計": "clock-fill", "カレンダー": "calendar-check-fill", "砂時計": "hourglass-split", "速い": "lightning-charge-fill",
    "検索": "search", "書類": "file-earmark-text-fill", "チェックリスト": "clipboard-check-fill", "フォルダ": "folder-fill", "メール": "envelope-fill",
    "電話": "telephone-fill", "会話": "chat-dots-fill", "質問": "question-circle-fill", "注意": "exclamation-triangle-fill", "禁止": "x-octagon-fill",
    "完了": "check-circle-fill", "安全": "shield-fill-check", "鍵": "lock-fill", "歯車": "gear-fill", "工具": "tools", "パソコン": "laptop-fill",
    "スマホ": "phone-fill", "クラウド": "cloud-fill", "データ": "database-fill", "サーバー": "hdd-stack-fill", "コード": "code-slash", "ロボット": "robot",
    "AI": "cpu-fill", "つながり": "diagram-3-fill", "リンク": "link-45deg", "更新": "arrow-repeat", "荷物": "box-seam-fill", "トラック": "truck",
    "カート": "cart-fill", "地図": "geo-alt-fill", "世界": "globe", "旗": "flag-fill", "目標": "bullseye", "ひらめき": "lightbulb-fill", "成長": "tree-fill",
    "ハート": "heart-fill", "星": "star-fill", "賞": "award-fill", "握手": "hand-thumbs-up-fill", "学び": "mortarboard-fill", "本": "book-fill",
    "健康": "heart-pulse-fill", "住まい": "house-fill", "休み": "cup-hot-fill", "子育て": "balloon-heart-fill", "カード": "credit-card-fill", "通知": "bell-fill",
    "QR": "qr-code-scan", "計算": "calculator-fill", "鉛筆": "pencil-fill", "一覧": "list-check", "ルート": "signpost-split-fill", "電球": "lightbulb-fill",
}
ARGC = dict(M=2, L=2, H=1, V=1, C=6, S=4, Q=4, T=2, A=7, Z=0)


def tokens(d):
    """円弧の旗（0/1）は区切りなしで続くことがあるため、命令ごとに読み分ける。"""
    i, cmd, out = 0, None, []
    num = re.compile(r"[\s,]*([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)", re.I)
    while i < len(d):
        m = re.compile(r"[\s,]*([a-zA-Z])").match(d, i)
        if m:
            cmd, i = m[1], m.end()
        elif not d[i:].strip(" ,\n"):
            break
        elif cmd in "Mm":
            cmd = "L" if cmd == "M" else "l"
        a = []
        for k in range(ARGC[cmd.upper()]):
            m = re.compile(r"[\s,]*([01])").match(d, i) if cmd in "Aa" and k in (3, 4) else num.match(d, i)
            a.append(float(m[1]))
            i = m.end()
        out.append((cmd, a))
    return out


def arc(x1, y1, rx, ry, phi, large, sweep, x2, y2):
    """円弧 → 3次ベジェ（SVG 仕様 F.6 の変換）。"""
    if (x1, y1) == (x2, y2):
        return []
    if not rx or not ry:
        return [(x1, y1, x2, y2, x2, y2)]
    rx, ry, p = abs(rx), abs(ry), math.radians(phi)
    c, s = math.cos(p), math.sin(p)
    dx, dy = (x1 - x2) / 2, (y1 - y2) / 2
    a, b = c * dx + s * dy, -s * dx + c * dy
    k = a * a / rx / rx + b * b / ry / ry
    if k > 1:
        rx, ry = rx * math.sqrt(k), ry * math.sqrt(k)
    den = rx * rx * b * b + ry * ry * a * a
    q = math.sqrt(max(0, (rx * rx * ry * ry - den) / den)) * (-1 if large == sweep else 1)
    cx_, cy_ = q * rx * b / ry, -q * ry * a / rx
    cx, cy = c * cx_ - s * cy_ + (x1 + x2) / 2, s * cx_ + c * cy_ + (y1 + y2) / 2
    t1 = math.atan2((b - cy_) / ry, (a - cx_) / rx)
    dt = math.atan2((-b - cy_) / ry, (-a - cx_) / rx) - t1
    dt += 2 * math.pi if sweep and dt < 0 else -2 * math.pi if not sweep and dt > 0 else 0
    n = math.ceil(abs(dt) / (math.pi / 2) - 1e-9)
    st, out = dt / n, []
    h = 4 / 3 * math.tan(st / 4)
    pt = lambda u, v: (cx + c * rx * u - s * ry * v, cy + s * rx * u + c * ry * v)
    for i in range(n):
        t, e = t1 + i * st, t1 + (i + 1) * st
        out.append((*pt(math.cos(t) - h * math.sin(t), math.sin(t) + h * math.cos(t)),
                    *pt(math.cos(e) + h * math.sin(e), math.sin(e) - h * math.cos(e)), *pt(math.cos(e), math.sin(e))))
    return out


def absolute(d):
    x = y = sx = sy = 0.0
    prev, ctrl, out = "", (0, 0), []
    for cmd, a in tokens(d):
        C, r = cmd.upper(), cmd.islower()
        if C == "Z":
            out.append(["Z"])
            x, y = sx, sy
        elif C in "HV":
            x, y = (a[0] + (x if r else 0), y) if C == "H" else (x, a[0] + (y if r else 0))
            out.append(["L", x, y])
        elif C == "A":
            ex, ey = a[5] + (x if r else 0), a[6] + (y if r else 0)
            out += [["C", *q] for q in arc(x, y, a[0], a[1], a[2], a[3], a[4], ex, ey)]
            x, y = ex, ey
        else:
            a = [v + ((x, y)[i % 2] if r else 0) for i, v in enumerate(a)]
            if C == "S":
                a = [2 * x - ctrl[0], 2 * y - ctrl[1], *a] if prev in "CS" and prev else [x, y, *a]
            if C in "QT":
                q = a[:2] if C == "Q" else [2 * x - ctrl[0], 2 * y - ctrl[1]] if prev in "QT" and prev else [x, y]
                e = a[-2:]
                out.append(["C", *(p + 2 / 3 * (v - p) for p, v in zip((x, y), q)), *(p + 2 / 3 * (v - p) for p, v in zip(e, q)), *e])
                ctrl = q
            else:
                out.append([{"S": "C"}.get(C, C), *a])
                ctrl = a[-4:-2] if C in "CS" else (0, 0)
            x, y = a[-2:]
            if C == "M":
                sx, sy = x, y
        prev = C
    return [[c[0], *(round(v * 100) for v in c[1:])] for c in out]


def main():
    src, data = Path(sys.argv[1]), {}
    for ja, name in NAMES.items():
        svg = (src / f"{name}.svg").read_text(encoding="utf-8")
        if re.search(r"<(circle|rect|g|ellipse|polygon)\b", svg):
            sys.exit(f"{name}: path 以外の図形があります")
        data[ja] = dict(src=name, paths=[absolute(d) for d in re.findall(r'<path[^>]*?\sd="([^"]+)"', svg)])
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    print(f"{len(data)}種類、{OUT.stat().st_size // 1024}KB")


if __name__ == "__main__":
    main()
