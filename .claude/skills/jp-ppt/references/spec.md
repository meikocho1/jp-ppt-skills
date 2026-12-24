# スライド定義（JSON）の書き方

## 全体

```json
{
  "category": "consulting | dev | sales | ir | company",
  "scenario": {"audience": "誰が", "decision": "何を決めるか", "conclusion": "結論"},
  "meta": {"title": "必須。改行は \n", "subtitle": "", "client": "〇〇株式会社 御中", "author": "", "date": "",
           "confidential": "社外秘", "footer": "© 会社名", "cover_note": "表紙下の注記",
           "logo": "logo.png", "cover_image": "photo.jpg", "cover_alt": "写真の説明"},
  "theme": {"main": "1F3A5F", "accent": "C8553D", "sub": "5B7C99", "font": "Meiryo", "frame": "rule"},
  "slides": [ ... ]
}
```

- 表紙は `meta` から自動で作る。`scenario` は必須で、表紙のノートに残る。**配布前に消すかどうかを利用者に確認する。**
- `theme` は省略可。白文字を載せるので、明るすぎる色は使えず、使える近い色を示して止まる。`main` だけ変えると `sub` は自動で合わせる。
- 画像のパスは、この JSON からの相対パスか絶対パス。PNG と JPEG が使える（SVG は PNG に書き出す）。写真に残った撮影場所などの情報は消して入れる。
- ロゴは表紙と本文の右上に入る（レイアウト側にあるので、PowerPoint のスライドマスターで一括して直せる）。

### ページの枠（`theme.frame`）

| 値 | 見た目 | 既定にしている用途 |
|---|---|---|
| `rule` | 見出しの下に線。かたい | consulting |
| `topbar` | 上に細い帯。すっきり | dev |
| `pill` | 左の帯と、章の札。親しみやすい | sales |
| `band` | 見出しに淡い帯。落ち着いた | ir |
| `border` | 全体を主色で縁取り。にぎやか | company |

## どのスライドにも書けるもの

| 項目 | 内容 |
|---|---|
| `type` | 下の一覧から選ぶ |
| `title` | 見出し。1行（全角約35字）まで |
| `lead` | リード文。見出しの下に2行まで |
| `takeaway` | 下部の帯に出す、そのページの結論 |
| `source` | 出典・注記 |
| `notes` | 発表者ノート |
| `kicker` | 見出しの上の小さな札（章の名前など）。`section` を使うと自動で入る |

`**強調**` で太字＋強調色になる。1ページに1〜2か所まで。Markdown の他の記法（バッククォートなど）は記号のまま表示される。
文の途中の `\n` は改行になる。枠が狭いところで不自然に折り返すときに使う。
`items` には文字列か `{"t": "文", "sub": ["下位の文"]}` を並べる。

## 種類の選び方

| 伝えたい関係 | type |
|---|---|
| 結論の要約 | `summary` |
| 量・推移・増減の内訳 | `chart` |
| 少数の重要な数字 | `kpi` |
| 1つの主張を、2〜3種類の見せ方で支える | `mix` |
| 理由・特長・読み取りを2〜6点 | `points` |
| 一番見せたい1文、お客様の声、問い合わせ先 | `callout` |
| 写真・画面・絵柄 | `image` |
| 複数案を複数の観点で比べる | `table` |
| 前後・2つの対比 | `compare` |
| 並列の要素 | `cards` |
| 原因・論点の分解 | `tree` |
| 2軸での位置づけ | `matrix` |
| 手順・流れ | `process` |
| 期間のある工程 | `roadmap` |
| システム構成・階層 | `arch` |
| コード・設定・ログ | `code` |
| 1文だけを印象づける | `message` |
| 目次 / 章の区切り / 締め | `agenda` / `section` / `closing` |
| 上のどれにも当てはまらない文章 | `bullets` |

`bullets` は最後の手段。箇条書きにしたくなったら、項目どうしの関係（並列・順序・因果・対比）を先に考える。

## 種類ごとの項目

```jsonc
{"type":"agenda","items":["背景",{"t":"提案","sub":"3案を比べる","page":5}],"current":2}          // current で現在地を強調
{"type":"section","title":"現状と原因","lead":"省略可"}                        // 番号は自動
{"type":"summary","rows":[{"label":"現状","text":"..."}]}                     // 3〜5行
{"type":"bullets","items":[...],"side":{"title":"補足","items":[...]}}
{"type":"mix","dir":"cols","ratio":[6,5],"blocks":[{"type":"chart","heading":"枠の小見出し",...},{"type":"points",...}]}
    // 2〜4個。dir: cols 横に並べる / rows 縦に積む。ratio: 幅（高さ）の比。blocks の中にもう1段 mix を入れられる
{"type":"cards","cards":[{"tag":"札","title":"...","text":"...","icon":"検索","value":"240","unit":"時間","image":"a.jpg","alt":"説明"}]}  // 2〜6個。text の代わりに items も可。"numbered":true で番号の丸
{"type":"points","items":[{"title":"...","text":"...","icon":"上昇"}]}       // 2〜6個。icon が無ければ番号の丸
{"type":"callout","text":"見せたい1文","sub":"補足","icon":"会話","tone":"dark"}  // tone: dark / pale
{"type":"image","src":"photo.jpg","alt":"説明","caption":"図の説明","fit":"cover"}  // fit: cover 切り抜く / contain 全体（画面・図はこちら）
{"type":"image","icon":"会社","text":"横浜本社"}                              // 写真が無いときの絵柄
{"type":"kpi","items":[{"label":"売上高","value":"246","unit":"億円","delta":"前年比 +8.4%","note":"...","icon":"円"}]}  // 1〜6個
{"type":"compare","left":{"title":"現状","items":[...]},"right":{"title":"今後","items":[...]},"arrow":true}
{"type":"table","header":[...],"rows":[[...]],"widths":[3,2,2],"align":["l","c","r"],"highlight_col":2,"highlight_row":0}
{"type":"message","text":"大きく見せる1文","sub":"補足"}
{"type":"code","code":"複数行の文字列","points":["読みどころ"]}
{"type":"process","steps":[{"tag":"1週目","title":"契約","text":"...","icon":"書類"}]}      // 2〜6個。text の代わりに items も可
{"type":"roadmap","periods":["4月","5月"],"lanes":[{"name":"開発","bars":[{"from":0,"to":1,"text":"設計","hot":true}]}],"milestones":[{"at":1,"text":"承認"}]}
{"type":"arch","layers":[{"label":"入口","nodes":["名前",{"id":"gw","text":"表示名","hot":true}]}],"links":[["元","先","ラベル"]]}
{"type":"tree","root":"問い","children":[{"text":"要因","leaves":["根拠"],"hot":true}]}
{"type":"matrix","x":["左端","右端"],"y":["下端","上端"],"points":[{"text":"A案","x":0.7,"y":0.8,"hot":true}],"reading":[...]}
{"type":"closing","actions":[{"what":"...","who":"...","when":"..."}],"header":["ご承認事項","担当","期限"],"contact":["連絡先の行"]}   // どちらか一方でもよい
```

- `table`: `align` を省くと、数字の列は右、短い語の列は中央、文の列は左になる。比べる列に文が混じるときは指定してそろえる。
- 長さの目安（全角）: `roadmap` の帯は1列の幅あたり6〜8字、`process` の本文は40字、`reading` は1点40字まで。
- `roadmap`: `from` `to` は列の番号（0始まり、`to` の列も含む）。`milestones` の `at` は列の境目（1 = 1列目の終わり）。
- `arch`: 線は隣の層か、同じ層の隣どうしだけ引ける。
- `matrix`: `x` `y` は 0〜1。

- `mix` に入れられないもの: `agenda` `message` `closing` `roadmap` `arch` `code`。これらは1ページを使う。
- 使える `icon`: 人、チーム、役員、会社、工場、店舗、お金、円、財布、上昇、下降、グラフ、円グラフ、時計、カレンダー、砂時計、速い、検索、書類、チェックリスト、フォルダ、メール、電話、会話、質問、注意、禁止、完了、安全、鍵、歯車、工具、パソコン、スマホ、クラウド、データ、サーバー、コード、ロボット、AI、つながり、リンク、更新、荷物、トラック、カート、地図、世界、旗、目標、ひらめき、成長、ハート、星、賞、握手、学び、本、健康、住まい、休み、子育て、カード、通知、QR、計算、鉛筆、一覧、ルート、電球

## グラフ

```jsonc
{"type":"chart",
 "chart":{"kind":"column","title":"売上高","unit":"億円","format":"#,##0","categories":["24年度","25年度"],
          "series":[{"name":"売上高","values":[412,436]}],"highlight":[1]},
 "reading":["**読み取り**を2〜3点"], "source":"出所：..."}
```

- 1枚に複数置くときは `chart` の代わりに `charts: [...]`（3個まで）。
- `kind`: `column` 縦棒 / `bar` 横棒 / `line` 折れ線 / `stacked` 積み上げ / `stacked_bar` / `stacked100` 構成比 / `doughnut` / `waterfall` 増減要因
- `format`: `0.0`、`0"%"` など。パーセントは 12.5 のように書き、`unit` を `%` にする。
- `min`: 折れ線だけ指定できる。0 から始めないときは `source` に書く。
- 2軸の複合グラフは作れない。棒（金額）と折れ線（率）を `charts` で左右に並べる。
- `waterfall` は `categories` / `series` の代わりに `items`:
  `[{"name":"前期","value":24,"total":true},{"name":"増収","value":5},{"name":"費用増","value":-2},{"name":"当期","value":27,"total":true}]`
  合計が合わないと止まる。細い棒の数字は文字として置かれるため、後から PowerPoint で値を変えたら数字も手で直す。
