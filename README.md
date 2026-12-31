# Masugrid Studio

お客様から受け取った Excel の様式から、[Masugrid](https://github.com/ibuki-aizawa/masugrid) のテーマ（`theme.yaml` と `template.xlsx`）を作る道具です。
ブラウザーの中だけで動き、開いた様式をどこにも送りません。

まだ作り始めの版です。

![元の様式と、作ったテーマで変換した Excel を並べた画面](docs/studio.png)

## できること

1. **差し込み**: 様式を開くと、表紙、毎ページの上に付く枠、文書名や版を差し込むところの見当を付けます。違うところは、紙面を押して直します。
2. **見出しと表**: フォント、見出し、表、変更履歴の列を様式から読み取ります。様式のマスを押して、手本を選び直せます。
3. **見比べる**: 元の様式と、見本の原稿を変換した Excel を並べて見ます。写せなかったところも出ます。
4. **書き出す**: テーマ一式を zip で保存します。

書き出したテーマは、Masugrid の[プレイグラウンド](https://ibuki-aizawa.github.io/masugrid/)かコマンドで使えます。

```sh
masugrid spec.md --theme 画面設計書/theme.yaml
```

変更履歴の列を変えたテーマは、npm の `masugrid` 0.2.0 ではまだ読めません。その次の版か、[main](https://github.com/ibuki-aizawa/masugrid) で使えます。

## まだできないこと

- 途中まで直した内容の保存
- 図形の影、角の丸み、グラフ、条件付き書式、入力規則、コメントの写し取り
- 目次の段組みと、見出し番号の形を様式に合わせること
- 古い `.xls` と、パスワードの付いた Excel

LibreOffice での見え方は確かめていますが、本物の Excel ではまだ確かめていません。提出の前に、一度 Excel で開いて見てください。

## 開発

Node.js 22.18 以上を使います。Masugrid の本体を、このリポジトリの中の `masugrid/` に置いて使います。

```sh
git clone https://github.com/ibuki-aizawa/masugrid-studio
cd masugrid-studio
git clone https://github.com/ibuki-aizawa/masugrid
npm ci && npm ci --prefix masugrid
npm run check   # 型
npm test
npm run build   # dist/ にページを作る
```

| 場所 | 中身 |
| --- | --- |
| `src/read.ts` | 様式の xlsx を読む |
| `src/guess.ts`、`src/style.ts` | 表紙、枠、差し込み、見た目の見当を付ける |
| `src/build.ts` | `theme.yaml`、`template.xlsx`、見本の原稿を作る |
| `web/` | 画面 |
| `examples/form.xlsx` | 見本の様式。`node scripts/example.ts` で作り直す。会社と人は架空 |

不具合の報告に様式を付けるときは、公開してよいものだけにしてください。

## ライセンス

[Apache License 2.0](LICENSE)
