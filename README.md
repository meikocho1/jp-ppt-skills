# jp-ppt-skills

日本企業向けの PowerPoint（.pptx）を作る、Claude Code 用のスキル集です。シナリオ（話の流れ）の設計から、編集できる .pptx の作成、検査まで行います。

| スキル | 用途 |
|---|---|
| `jp-ppt` | メイン。用途の判定、シナリオ設計、作成、検査 |
| `jp-ppt-consulting` | 提案・調査報告 |
| `jp-ppt-dev` | 設計・技術・障害報告 |
| `jp-ppt-sales` | 営業・サービス紹介 |
| `jp-ppt-ir` | 決算・IR |
| `jp-ppt-company` | 会社紹介・採用 |

## 使い方

`.claude/skills/` の6フォルダを、まとめて `~/.claude/skills/` かプロジェクトの `.claude/skills/` にコピーします。用途別スキルは `jp-ppt` のスクリプトを使うため、隣に並べて置いてください。

その後、Claude Code で「〇〇の資料をパワポで作って」と頼むか、`/jp-ppt-consulting` のように直接呼びます。

必要なもの: [uv](https://docs.astral.sh/uv/)（または python-pptx の入った Python）。画像での確認には LibreOffice と poppler も使います。

## 見本

`samples/` に用途別の5本があります。会社名と数値はすべて架空です。

## 型の根拠

公開されている日本語スライド（PowerPoint 製と確認できた PDF）124件を計測しました。方法と限界は [research.md](.claude/skills/jp-ppt/references/research.md)、出典の URL は [sources.csv](.claude/skills/jp-ppt/references/sources.csv) にあります。元の資料は同梱していません。

## 既知の限界

- PowerPoint 実機での表示は未確認です（LibreOffice で確認）。
- 会社のテンプレート（.potx）への差し込みには対応していません。
- 会社紹介・採用の型は、実例が5件と少ないため参考程度です。

## ライセンス

MIT
