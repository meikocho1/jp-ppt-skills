# このリポジトリの更新ルール

- スキルの本体は `.claude/skills/`。`.agents/skills` はそこへのリンクなので、両方を直す必要はない。
- 更新するときは毎回、版を上げる。番号の決め方は `CHANGELOG.md` の冒頭。
  1. `CHANGELOG.md` に新しい版の節を書く
  2. `uv run --with python-pptx python tools/release.py X.Y.Z`（検査、見本、zip、版番号をまとめて更新する）
  3. 見本の画像を見て、崩れがないか確かめる。見本が変わったら `uv run --with pillow python tools/build_readme.py` で README の画像も作り直す
  4. 公開してよいか確認してから、表示されたコマンドで commit・タグ・push・リリースを行う
- 計測に使った他社の資料や、そのロゴ・写真・画面は、このリポジトリに入れない。見本のロゴは架空のもの。
