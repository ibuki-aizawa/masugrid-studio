import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { build, TEMPLATE } from "../src/build.ts";
import { read, unpack, type Handoff } from "../src/handoff.ts";
import { STARTS } from "../src/scratch.ts";
import { convert } from "../masugrid/src/index.ts";

const TEXT = "---\nmasugrid: '0.1'\ntitle: 在庫管理システム\ndate: 2027-01-05\ntheme: my.yaml\nvariables:\n  project: 棚卸し\n---\n\n# はじめに\n\n本文\n";
const given = (over: Partial<Handoff> = {}): Handoff => ({ version: 1, text: TEXT, name: "試し", theme: JSON.stringify({ extends: "standard" }), notes: [], ...over });

test("プレイグラウンドから渡された原稿の値と、テーマの見た目で始める", async () => {
  const { form, plan, notes } = await unpack(given({ theme: JSON.stringify({ extends: "mono", headings: { h1: { color: "C00000", fill: "FFEEEE" } }, page: { orientation: "landscape" } }) }), STARTS);
  assert.equal(plan.name, "試し をもとにしたテーマ");
  assert.equal(form.sheets[0]!.orientation, "landscape");
  assert.deepEqual([plan.look.headings[0].color, plan.look.headings[0].fill, plan.look.table.headFill], ["C00000", "FFEEEE", "D9D9D9"]);
  assert.deepEqual([plan.samples.title, plan.samples.date, plan.samples.project, plan.samples.theme, plan.samples.masugrid], ["在庫管理システム", "2027-01-05", "棚卸し", undefined, undefined]);
  assert.deepEqual(notes, []);
});

test("雛形のあるテーマは、表紙とページ枠を雛形から、見た目を設定から取る", async () => {
  const template = (await readFile(join(import.meta.dirname, "../masugrid/examples/themes/customer.xlsx"))).toString("base64");
  const { form, plan, notes } = await unpack(given({ template, theme: JSON.stringify({ extends: "standard", excelTemplate: "customer.xlsx", headings: { h1: { lineColor: "006E5A" } }, table: { headFill: "D9EAD3" }, mermaid: { theme: "forest" } }) }), STARTS);
  assert.deepEqual([plan.cover, plan.body, plan.look.headings[0].lineColor, plan.look.table.headFill], [0, 1, "006E5A", "D9EAD3"]);
  assert.deepEqual(notes, []);
  const kit = build(form, plan);
  assert.match(kit.theme, /forest/); // 画面で編集できない設定も残る
  await convert(TEXT, { theme: "theme.yaml", versionMismatch: "warn", loadFile: async (path) => (path.endsWith(TEMPLATE) ? kit.template : new TextEncoder().encode(kit.theme)) });
});

test("形の違うものは受け取らず、書き間違いのある原稿は受け取る", async () => {
  assert.equal(read("{"), undefined);
  assert.equal(read("null"), undefined);
  assert.equal(read(JSON.stringify({ ...given(), version: 2 })), undefined);
  assert.deepEqual(read(JSON.stringify(given())), given());
  assert.deepEqual((await unpack(given({ text: "---\ntitle: [\n---\n" }), STARTS)).plan.samples, {});
});
