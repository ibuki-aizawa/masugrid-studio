import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { strToU8, zipSync } from "fflate";
import { convert } from "../masugrid/src/index.ts";
import { readSheets } from "../masugrid/web/preview.ts";
import { documentIn } from "../src/reopen.ts";
import { lineOf, placeOf, regions } from "../web/regions.ts";

const theme = strToU8(await readFile(join(import.meta.dirname, "../themes/minimal.yaml"), "utf8"));
const MD = `---
title: 予約
---

# 申請

受付の流れです。

## 画面

| 項目 | 型 |
| --- | --- |
| 開始 | 日時 |
| 人数 | 数値 |

# 承認

## 画面

承認の画面です。
`;

test("キャンバスの場所と原稿の行が、どちらからもたどれる", async () => {
  const xlsx = await convert(MD, { theme: "theme.yaml", loadFile: async () => theme }), bodies = readSheets(xlsx).filter((s) => /申請|承認/.test(s.name));
  assert.equal(bodies.length, 2);
  const zones = regions(bodies, MD, []).flat(), lines = MD.split("\n"), find = (s: string, from = 0) => lines.findIndex((l, i) => i >= from && l.includes(s));
  const heads = zones.filter((z) => z.what === "h2");
  assert.deepEqual(heads.map((z) => z.line), [find("## 画面"), find("## 画面", find("# 承認"))]); // 同じ見出しが2つあっても取り違えない
  const table = zones.find((z) => z.what === "table")!;
  assert.equal(lineOf(MD, table, table.rows.find((r) => r.text.includes("人数"))!.text), find("人数"));
  const at = placeOf(MD, zones, find("人数"))!;
  assert.equal(zones[at.zone], table);
  assert.match(table.rows[at.row!]!.text, /人数/);
  assert.equal(zones[placeOf(MD, zones, find("承認の画面"))!.zone]!.what, "body");
});

test("原稿と画像の zip は、テーマやドラフトと見分ける", () => {
  const md = strToU8("# 章");
  assert.deepEqual(documentIn(zipSync({ "a/spec.md": md, "a/images/x.png": Uint8Array.of(1), "__MACOSX/a/._spec.md": md }))?.map((f) => f.name), ["spec.md", "x.png"]);
  assert.equal(documentIn(zipSync({ "a/theme.yaml": theme, "a/sample.md": md })), undefined);
  assert.equal(documentIn(zipSync({ "draft.json": md, "a.md": md })), undefined);
  assert.equal(documentIn(md), undefined);
});
