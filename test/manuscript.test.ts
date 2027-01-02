import assert from "node:assert/strict";
import { test } from "node:test";
import { chapters, decode, editTable, enter, front, fromTsv, inLink, insert, nameOf, outline, pictures, placed, prefix, renamePicture, setFront, setTitle, starter, tableAt, titleOf, valuesOf } from "../src/manuscript.ts";

const MD = `---
# 提出用
title: 予約 設計書
version: 1.10
revisions:
  - version: "1.0"
    description: 新規
---

# はじめに

| a | b |
| --- | --- |
| 1 | 2 |

\`\`\`sh
# ここは見出しではない
| x |
| y |
\`\`\`

## 画面 \`F-01\`

![図](images/a%20b.png) ![外](https://example.com/x.png)
`;

test("見出しと表を、行の番号と一緒に見つける", () => {
  assert.deepEqual(outline(MD).map((m) => [m.kind, m.level, m.text, m.line]), [["heading", 1, "はじめに", 9], ["table", 0, "", 11], ["heading", 2, "画面F-01", 21]]);
  assert.deepEqual(pictures(MD), ["images/a%20b.png"]);
});
test("画像を使っている行がわかり、名前を変えると原稿の書き方も合う", () => {
  const md = "---\ntitle: x\n---\n\n![a](images/a.png)\n\n```\n![a](images/a.png)\n```\n\n<!-- ![a](a.png) -->\n\n![b](<docs/a.png> \"図\") と ![外](https://example.com/a.png) と ![c](b.png)\n";
  assert.deepEqual(placed(md), [{ path: "images/a.png", line: 4 }, { path: "docs/a.png", line: 12 }, { path: "b.png", line: 12 }]);
  const next = renamePicture(md, "a.png", "新しい 図(1).jpg"), name = inLink("新しい 図(1).jpg");
  assert.equal(next, md.replace("images/a.png", `images/${name}`).replace("docs/a.png", `docs/${name}`));
  assert.deepEqual(pictures(next).map(nameOf), ["新しい 図(1).jpg", "新しい 図(1).jpg", "b.png"]);
});
test("文書情報は、直した項目だけを書き換える", () => {
  assert.equal(front(MD)!.fields.version, "1.10");
  const next = setFront(MD, "author", "佐藤: 一郎");
  assert.match(next, /^---\n# 提出用\ntitle: 予約 設計書\nversion: 1\.10\n/);
  assert.equal(front(next)!.fields.author, "佐藤: 一郎");
  assert.equal(next.slice(next.indexOf("# はじめに")), MD.slice(MD.indexOf("# はじめに")));
  assert.equal(front(setFront(MD, "version", "2.0"))!.fields.version, "2.0");
  assert.equal(setFront(MD, "title", "予約 設計書"), MD);
  assert.deepEqual(front(setFront(MD, "revisions", [{ version: "1.1", date: "2027/01/01" }]))!.revisions, [{ version: "1.1", date: "2027/01/01" }]);
});
test("文書情報がない原稿にも足せて、壊れた文書情報には触れない", () => {
  assert.equal(setFront("# 題\n", "title", "あ"), "---\ntitle: あ\n---\n\n# 題\n");
  assert.equal(setFront("---\na: [\n---\n本文", "title", "あ"), "---\na: [\n---\n本文");
  assert.equal(front("---\na: [\n---\n本文"), undefined);
  assert.equal(titleOf("# 最初の題\n\n## 章\n"), "最初の題");
  assert.equal(titleOf("# 章\n\n本文"), "");
  assert.equal(titleOf(starter(["author"], [{ label: "版", field: "version" }, { label: "日付", field: "date" }], "2027/01/01")), "新しい仕様書");
});
test("Excel からコピーした範囲を表にする", () => {
  assert.equal(fromTsv("項目\t型\r\n会議室\t\"選択\n必須\"\r\na|b\t\r\n"), "| 項目   | 型               |\n| ------ | ---------------- |\n| 会議室 | 選択<br>必須     |\n| a\\|b   |                  |".replace(/型 {15}/, "型" + " ".repeat(14)).replace(/-{16}/, "-".repeat(12)).replace("必須     ", "必須 ").replace(/型 +\|/, "型           |").replace(/\| {18}\|/, "|              |"));
  assert.equal(fromTsv("ふつうの文"), undefined);
});
test("表の中で、セルの移動と、行と列の追加と削除ができる", () => {
  const t = "前\n\n| a | b |\n| --- | :-: |\n| 1 | 2 |\n\n後", at = t.indexOf("2");
  assert.deepEqual([tableAt(t, at)!.row, tableAt(t, at)!.col], [2, 1]);
  const more = editTable(t, at, "next")!;
  assert.equal(more.text.split("\n").length, t.split("\n").length + 1);
  assert.deepEqual([tableAt(more.text, more.at)!.row, tableAt(more.text, more.at)!.col], [3, 0]);
  const wide = editTable(t, t.indexOf("1"), "colAdd")!;
  assert.deepEqual(tableAt(wide.text, wide.at)!.rows[0], ["a", "", "b"]);
  assert.match(wide.text, /\| :-: \|/);
  assert.equal(editTable(editTable(t, at, "colDrop")!.text, t.indexOf("| a"), "rowDrop"), undefined);
  assert.equal(tableAt(t, 0), undefined);
});
test("箇条書きの続きと、見出しの付け外し", () => {
  assert.equal(enter("- a", 3)!.text, "- a\n- ");
  assert.equal(enter("9. a", 4)!.text, "9. a\n10. ");
  assert.equal(enter("- a\n- ", 6)!.text, "- a\n");
  assert.equal(enter("本文", 2), undefined);
  assert.equal(prefix("a\nb", 0, 3, "bullet").text, "- a\n- b");
  assert.equal(prefix("- a\n- b", 0, 7, "number").text, "1. a\n2. b");
  assert.equal(prefix("### a", 2, 2, "heading").text, "a");
  assert.equal(insert("a\nb", 1, "X").text, "a\n\nX\n\nb");
});
test("Shift_JIS と、BOM 付きの原稿を読む", () => {
  assert.equal(decode(Uint8Array.from([0x93, 0xfa, 0x96, 0x7b, 13, 10])), "日本\n");
  assert.equal(decode(new TextEncoder().encode("\ufeff日本")), "日本");
});
test("「# 文書名」と「## 章」の書き方でも、変換したときと同じ深さに数える", () => {
  const md = "# 予約\n\n## はじめに\n\n### 目的\n";
  assert.deepEqual(chapters(md).marks.map((m) => [m.level, m.text]), [[1, "はじめに"], [2, "目的"]]);
  assert.equal(setTitle(md, "貸出"), "# 貸出\n\n## はじめに\n\n### 目的\n");
  assert.equal(titleOf(setTitle(`---\ntitle: 予約\n---\n\n${md}`, "貸出")), "貸出");
  assert.match(setTitle(`---\ntitle: 予約\n---\n\n${md}`, "貸出"), /title: 貸出\n---\n\n# 貸出/);
  assert.deepEqual(valuesOf(md, ["author"]), { author: " ", title: "予約" });
});
