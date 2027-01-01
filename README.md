# Masugrid Studio

Markdown から Excel 方眼紙を作る [Masugrid](https://github.com/ibuki-aizawa/masugrid) の、テーマ（`theme.yaml` と `template.xlsx`）を画面で作る道具です。
ブラウザーの中だけで動き、開いたファイルをどこにも送りません。

まだ作り始めの版です。

![表紙に押印欄を置いているところ](docs/studio.png)

## 始め方は2つ

- **はじめから作る**: 用意した5つの形か白紙を選び、色、フォント、見出し、表、表紙を画面で決めます。
- **様式を取り込む**: お客様や会社の Excel の様式から、表紙、ページ枠、見出しと表の見た目を読み取ります。取り込んだあとも、同じ画面で直せます。

## 作りかけの保存

直すたびに、作りかけをブラウザーの中（IndexedDB）に自動で保存します。ページを閉じても、入口の「作りかけ」から続けられます。取り込んだ様式と画像も一緒に残り、どこにも送りません。要らなくなったら、同じ一覧で消せます。

ブラウザーのデータを消すと、作りかけもなくなります。Safari は、7日ほど使わないサイトのデータを消すことがあります。長く残すときや別の端末で続けるときは、編集画面の左上のメニューの「作りかけをファイルに保存」で zip にします。zip は、入口の「作りかけのファイルを開く」か、同じメニューの「作りかけや様式を開く」で開けます。

Mac の Safari は、設定によって、ダウンロードした zip を自動でフォルダーに展開します。そのときは、フォルダーを Finder で圧縮した zip を開いてください。

## できること

1つの画面で、どのページも直せます。左に一覧、中央に紙面、右に設定があり、紙面か一覧で選んだものの設定が右に出ます。紙面には、見本の原稿を変換した Excel の全ページが並び、直した結果がそのまま見えます。

- **部品を置く**: 表紙とページ枠に、文字、文書ごとに変わる項目、ロゴ、押印欄、四角、線を置きます。ドラッグか矢印キーで動かし、角か辺を持って大きさを変えます。文字は、紙面の上でダブルクリックすると直せます。
- **見出しと表**: 紙面の見出しや表を押して、大きさ、色、線を変えます。同じ段の見出しや、ほかの表も一緒に変わります。
- **全体**: 基調の色を選ぶと、全体の色がそろいます。フォント、用紙の向き、ヘッダーとフッターもここで変えます。印刷範囲は、表紙を選んで決めます。変更履歴、目次、表紙、ページ枠は、一覧で付け外しできます。
- **見比べる**（様式を取り込んだとき）: 元の様式を、できた Excel の下に並べます。写せなかったところも出ます。
- **書き出す**: テーマ一式を zip で保存します。

「書き出す」から、作ったテーマを[テーマギャラリー](https://ibuki-aizawa.github.io/masugrid-themes/)に投稿することもできます。ギャラリーは YAML だけを受け付けるので、表紙は決まった形に変わり、ロゴやページ枠は載りません。載らないものと公開される文字は、進む前に画面に出ます。

書き出したテーマは、Masugrid の[プレイグラウンド](https://ibuki-aizawa.github.io/masugrid/)かコマンドで使えます。

```sh
masugrid spec.md --theme 画面設計書/theme.yaml
```

変更履歴の列を変えたテーマは、npm の `masugrid` 0.2.0 ではまだ読めません。その次の版か、[main](https://github.com/ibuki-aizawa/masugrid) で使えます。

## まだできないこと

- 部品をいくつもまとめて選び、一緒に動かすこと
- 「元に戻す」の履歴の保存。作りかけを開き直すと、それより前には戻せません
- 表紙の部品を斜めに置くこと、文字の一部だけの色や太さを変えること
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
| `src/parts.ts` | 表紙に置く部品と、紙の大きさ |
| `src/scratch.ts`、`themes/` | はじめから作るときの出発点 |
| `src/build.ts` | `theme.yaml`、`template.xlsx`、見本の原稿を作る |
| `src/draft.ts` | 作りかけを1つのファイルにする、読み戻す |
| `web/main.ts` | 画面。入口、紙面、一覧、道具、キー |
| `web/panels.ts`、`web/parts.ts` | 右の設定 |
| `web/canvas.ts`、`web/editor.ts`、`web/regions.ts` | 紙面の移動と拡大、部品をつかむ所、見出しや表の場所 |
| `web/keep.ts` | 作りかけをブラウザーの中に置く |
| `examples/form.xlsx` | 見本の様式。`node scripts/example.ts` で作り直す。会社と人は架空 |

不具合の報告に様式を付けるときは、公開してよいものだけにしてください。

## ライセンス

[Apache License 2.0](LICENSE)

`themes/` の4つのテーマは [masugrid-themes](https://github.com/ibuki-aizawa/masugrid-themes) から写したもので、[CC0 1.0](themes/LICENSE) です。
