# jp-ppt-skills

日本企業向けの PowerPoint（.pptx）を作る、AI 用のスキル集です。Claude・ChatGPT（Codex）・Gemini が共通で読める SKILL.md 形式です。シナリオ（話の流れ）の設計から、編集できる .pptx の作成、検査まで行います。

| スキル | 用途 |
|---|---|
| `jp-ppt` | メイン。用途の判定、シナリオ設計、作成、検査 |
| `jp-ppt-consulting` | 提案・調査報告 |
| `jp-ppt-dev` | 設計・技術・障害報告 |
| `jp-ppt-sales` | 営業・サービス紹介 |
| `jp-ppt-ir` | 決算・IR |
| `jp-ppt-company` | 会社紹介・採用 |

## 使い方

インストール後は、メモや文章を渡して「この内容をパワポにして」と頼むだけです。用途とシナリオは自動で選ばれます。

最初に1回だけ、ロゴ・会社の色・雰囲気・写真を聞かれます。ロゴ（PNG か JPEG）を渡すと、資料の色もロゴに合わせます。「おまかせ」と言えば、用途に合う既定の見た目で作ります。

| 使う AI | 入れ方 |
|---|---|
| Claude Code | `.claude/skills/` の6フォルダを `~/.claude/skills/` にコピー |
| Codex（ChatGPT の CLI・アプリ） | 同じ6フォルダを `~/.agents/skills/` にコピー |
| Gemini CLI | 同じ6フォルダを `~/.agents/skills/` か `~/.gemini/skills/` にコピー |
| ChatGPT・Gemini の Web 版 | `dist/jp-ppt.zip`（1本にまとめた版）をスキルの画面から登録 |

- このリポジトリを開いて使う場合、コピーは不要です（`.agents/skills` は `.claude/skills` へのリンク）。
- 6フォルダは隣に並べて置いてください。用途別スキルが `jp-ppt` のスクリプトを使います。
- Web 版でスキルを登録できるか、.pptx まで作れるかは、契約プランとコード実行の可否によります。作れない場合は、構成と `deck.json` を受け取り、手元でスクリプトを実行します。
- 版の番号は [VERSION](VERSION)、変更の内容は [CHANGELOG.md](CHANGELOG.md) にあります。更新の手順は [AGENTS.md](AGENTS.md) です。

必要なもの: [uv](https://docs.astral.sh/uv/)（または python-pptx の入った Python）。画像での確認には LibreOffice と poppler も使います。

## 見本

`samples/` に用途別の5本があります。会社名・ロゴ・数値はすべて架空です。画像は LibreOffice で描画したもので、PowerPoint では字幅が少し変わります。

### コンサルティング（物流拠点の再編提案）

[consulting.pptx](samples/consulting.pptx)

![コンサルティング（物流拠点の再編提案）](samples/images/consulting.jpg)

### 開発（注文システム刷新の設計レビュー）

[dev.pptx](samples/dev.pptx)

![開発（注文システム刷新の設計レビュー）](samples/images/dev.jpg)

### 営業（備品管理クラウドの紹介）

[sales.pptx](samples/sales.pptx)

![営業（備品管理クラウドの紹介）](samples/images/sales.jpg)

### 決算・IR（第2四半期の決算説明）

[ir.pptx](samples/ir.pptx)

![決算・IR（第2四半期の決算説明）](samples/images/ir.jpg)

### 会社紹介・採用

[company.pptx](samples/company.pptx)

![会社紹介・採用](samples/images/company.jpg)

## 型の根拠

公開されている日本語スライド（PowerPoint 製と確認できた PDF）124件を計測しました。方法と限界は [research.md](.claude/skills/jp-ppt/references/research.md)、出典の URL は [sources.csv](.claude/skills/jp-ppt/references/sources.csv) にあります。元の資料は同梱していません。

## 既知の限界

- PowerPoint 実機での表示は未確認です（LibreOffice で確認）。
- 会社のテンプレート（.potx）への差し込みには対応していません。
- 会社紹介・採用の型は、実例が5件と少ないため参考程度です。

## ライセンス

MIT

アイコンは [Bootstrap Icons](https://icons.getbootstrap.com/)（MIT）を変換したものです。表示は [ICONS_LICENSE.txt](.claude/skills/jp-ppt/assets/ICONS_LICENSE.txt) にあります。
