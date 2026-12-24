<img src="docs/readme/hero.jpg" alt="jp-ppt-skills：メモを渡すと、編集できるパワポになる。日本企業の資料の型で作る、AI 用スキル集。Claude・Codex・Gemini 共通の形式">

<p align="center">
<a href="#使い方">使い方</a>　｜　<a href="#5つの用途">5つの用途</a>　｜　<a href="#インストール">インストール</a>　｜　<a href="#知っておいてほしいこと">知っておいてほしいこと</a>　｜　<a href="CHANGELOG.md">更新履歴</a>
</p>

## 使い方

メモや文章を渡して、こう頼むだけです。

```text
この内容をパワポにして
```

<img src="docs/readme/steps.jpg" alt="1 メモを渡す。2 ロゴ・会社の色・雰囲気・写真を1回だけ答える。3 パワポを受け取る">

<sub>右の資料は、左のメモ（抜粋）とロゴから Codex が実際に作ったものです。内容とロゴは架空です。</sub>

- **用途と話の流れは自動で決まります。** 足りないことがあるときだけ、最初の質問にまとめて聞きます。
- **ロゴ（PNG か JPEG）を渡すと、資料の色もロゴに合わせます。** 「おまかせ」なら、用途に合う既定の見た目で作ります。
- **文字・表・グラフ・アイコンは、PowerPoint でそのまま直せます。**
- **文字のあふれや数字の不一致は、渡す前に自動で検査します。**

## 5つの用途

<table>
<tr>
<td width="46%"><a href="samples/images/consulting.jpg"><img src="docs/readme/consulting.jpg" alt="コンサルティングの見本：物流拠点の再編提案"></a></td>
<td>
<h3>コンサルティング</h3>
<b>提案・調査報告</b><br>
結論を先に置き、根拠・比較・進め方へ。社内の承認依頼にも使えます。<br><br>
見本：<a href="samples/consulting.pptx">物流拠点の再編提案（14枚・.pptx）</a><br>
<a href="samples/images/consulting.jpg">全ページを画像で見る</a><br>
<sub><code>jp-ppt-consulting</code></sub>
</td>
</tr>
<tr>
<td width="46%"><a href="samples/images/dev.jpg"><img src="docs/readme/dev.jpg" alt="開発・技術の見本：注文システム刷新の設計レビュー"></a></td>
<td>
<h3>開発・技術</h3>
<b>設計レビュー・技術選定・障害報告</b><br>
構成図、方式の比較、移行の手順、コードを載せられます。<br><br>
見本：<a href="samples/dev.pptx">注文システム刷新の設計レビュー（9枚・.pptx）</a><br>
<a href="samples/images/dev.jpg">全ページを画像で見る</a><br>
<sub><code>jp-ppt-dev</code></sub>
</td>
</tr>
<tr>
<td width="46%"><a href="samples/images/sales.jpg"><img src="docs/readme/sales.jpg" alt="営業の見本：備品管理クラウドの紹介"></a></td>
<td>
<h3>営業</h3>
<b>サービス紹介・提案</b><br>
困りごとから入り、効果、導入の流れ、料金へつなげます。<br><br>
見本：<a href="samples/sales.pptx">備品管理クラウドの紹介（9枚・.pptx）</a><br>
<a href="samples/images/sales.jpg">全ページを画像で見る</a><br>
<sub><code>jp-ppt-sales</code></sub>
</td>
</tr>
<tr>
<td width="46%"><a href="samples/images/ir.jpg"><img src="docs/readme/ir.jpg" alt="決算・IRの見本：第2四半期の決算説明"></a></td>
<td>
<h3>決算・IR</h3>
<b>決算説明・中期計画</b><br>
業績の表、増減の要因、通期の見通しを並べます。<br><br>
見本：<a href="samples/ir.pptx">第2四半期の決算説明（8枚・.pptx）</a><br>
<a href="samples/images/ir.jpg">全ページを画像で見る</a><br>
<sub><code>jp-ppt-ir</code></sub>
</td>
</tr>
<tr>
<td width="46%"><a href="samples/images/company.jpg"><img src="docs/readme/company.jpg" alt="会社紹介・採用の見本：会社紹介（採用候補者向け）"></a></td>
<td>
<h3>会社紹介・採用</h3>
<b>会社案内・採用説明</b><br>
事業、数字で見る会社、働き方、選考の流れを伝えます。<br><br>
見本：<a href="samples/company.pptx">会社紹介（採用候補者向け）（9枚・.pptx）</a><br>
<a href="samples/images/company.jpg">全ページを画像で見る</a><br>
<sub><code>jp-ppt-company</code></sub>
</td>
</tr>
</table>

<sub>見本の会社名・ロゴ・数値はすべて架空です。画像は LibreOffice で描画したもので、PowerPoint では字幅が少し変わります。</sub>

## インストール

このリポジトリを手元に置き、そのフォルダで、使う AI に合わせて実行します。

**Claude Code**

```sh
mkdir -p ~/.claude/skills && cp -R .claude/skills/jp-ppt* ~/.claude/skills/
```

**Codex・Gemini CLI**

```sh
mkdir -p ~/.agents/skills && cp -R .claude/skills/jp-ppt* ~/.agents/skills/
```

**ChatGPT・Gemini の Web 版**

[`dist/jp-ppt.zip`](dist/jp-ppt.zip)（1本にまとめた版）を、スキルの画面から登録します。

必要なものは [uv](https://docs.astral.sh/uv/)（または python-pptx の入った Python）です。画像での確認には LibreOffice と poppler も使います。

<details>
<summary><b>うまく動かないとき・詳しい条件</b></summary>

- 用途別のスキルは `jp-ppt` のスクリプトを使います。6フォルダは必ず隣に並べて置いてください。
- このリポジトリを開いて使う場合、コピーは不要です（`.agents/skills` は `.claude/skills` へのリンク）。
- Web 版でスキルを登録できるか、.pptx まで作れるかは、契約プランとコード実行の可否によります。作れない場合は、構成と `deck.json` を受け取り、手元でスクリプトを実行します。

</details>

## 知っておいてほしいこと

| 項目 | 内容 |
|---|---|
| **型の根拠** | 公開されている日本語スライド124件を計測しました。[方法と限界](.claude/skills/jp-ppt/references/research.md)と[出典の一覧](.claude/skills/jp-ppt/references/sources.csv)を公開しています。元の資料は同梱していません。 |
| **動作の確認** | Claude Code で開発し、Codex でもメモから作れることを確認しました。Gemini と Web 版は未確認です。 |
| **表示の確認** | LibreOffice で確認しました。PowerPoint 本体では未確認です。 |
| **会社のテンプレート** | .potx への差し込みには対応していません。 |
| **会社紹介・採用の型** | 計測した実例が5件と少ないため、参考程度です。 |

## 更新とライセンス

いまの版は [VERSION](VERSION)、変更の内容は [CHANGELOG.md](CHANGELOG.md)、更新の手順は [AGENTS.md](AGENTS.md) にあります。

ライセンスは [MIT](LICENSE) です。アイコンは [Bootstrap Icons](https://icons.getbootstrap.com/)（MIT）を変換したもので、表示は [ICONS_LICENSE.txt](.claude/skills/jp-ppt/assets/ICONS_LICENSE.txt) にあります。
