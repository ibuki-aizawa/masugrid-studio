import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { strFromU8, unzipSync } from "fflate";
import { parse } from "yaml";
import { convert } from "../masugrid/src/index.ts";
import { build, placeholders, TEMPLATE } from "../src/build.ts";
import { guess, items, type Plan } from "../src/guess.ts";
import { used } from "../src/keys.ts";
import { readForm, type Form } from "../src/read.ts";

const data = new Uint8Array(await readFile(join(import.meta.dirname, "../examples/form.xlsx")));
const open = (): { form: Form; plan: Plan } => { const form = readForm(data); return { form, plan: guess(form, "画面設計書") }; };
const run = (form: Form, plan: Plan) => {
  const kit = build(form, plan);
  return convert(kit.sample, { theme: "theme.yaml", loadFile: async (path) => (path.endsWith(TEMPLATE) ? kit.template : new TextEncoder().encode(kit.theme)) });
};
/** xlsx の中の、すべての文字 */
const words = (xlsx: Uint8Array) => Object.entries(unzipSync(xlsx)).filter(([name]) => name.endsWith(".xml")).map(([, x]) => strFromU8(x)).join("");

test("様式から、表紙とページ枠と本文の幅の見当を付ける", () => {
  const { form, plan } = open();
  assert.deepEqual(form.sheets.map((s) => s.name), ["表紙", "変更履歴", "本文"]);
  assert.deepEqual([plan.cover, plan.body, plan.frame, plan.left], [0, 2, 3, 1]);
});

test("文字の入ったマスとテキストボックスから、差し込む項目を見つける", () => {
  const { form, plan } = open();
  const found = Object.fromEntries([0, 2].flatMap((sheet) => items(form, plan, sheet)).filter((i) => plan.texts[i.id] !== undefined).map((i) => [`${i.sheet} ${i.text}`, used(plan.texts[i.id]!)]));
  assert.deepEqual(found["0 WMS-SD-012"], ["document_id"]);
  assert.deepEqual(found["0 倉庫管理システム更改\n画面設計書\n入出庫管理"], ["project", "title", "subsystem"]);
  assert.deepEqual(found["2 2026/12/18"], ["updated"]);
  assert.equal(plan.samples.project, "倉庫管理システム更改");
  assert.equal(found["0 承認"], undefined);
});

test("見出しと表と変更履歴の見た目を読み取る", () => {
  const { look } = open().plan;
  assert.deepEqual(look.found, { ...look.found, h1: true, h2: true, h3: true, table: true, history: true });
  assert.equal(look.headings[0]!.color, "375623");
  assert.equal(look.table.headFill, "E2EFDA");
  assert.deepEqual(look.history.columns!.map((c) => c.field), ["no", "version", "date", "kind", "place", "description", "author"]);
});

test("テーマ一式を作り、Masugrid で変換できる", async () => {
  const { form, plan } = open();
  const kit = build(form, plan);
  assert.equal(parse(kit.theme).excelTemplate, TEMPLATE);
  const all = words(await run(form, plan));
  for (const word of ["画面設計書", "WMS-SD-012", "社外秘", "変更箇所"]) assert.ok(all.includes(word), word);
  assert.ok(!all.includes("{{"), "差し込みが残っている");
});

test("元の様式の中身は、雛形に持ち込まない", () => {
  const { form, plan } = open();
  const template = words(build(form, plan).template);
  assert.ok(template.includes("{{document_id}}"));
  for (const word of ["WMS-SD-012", "佐藤", "担当の倉庫を最初に選んでおく"]) assert.ok(!template.includes(word), word);
});

test("差し込みや使うシートを変えても、変換できる", async () => {
  const { form, plan } = open();
  const secret = items(form, plan, 0).find((i) => i.text === "社外秘")!;
  plan.texts[secret.id] = "{{secrecy}}";
  plan.samples.secrecy = "関係者限り";
  assert.ok(placeholders(form, plan).includes("secrecy"));
  assert.ok(words(await run(form, plan)).includes("関係者限り"));
  for (const change of [{ cover: -1 }, { body: -1, frame: 0 }, { frame: 0 }]) {
    const next = open();
    Object.assign(next.plan, change);
    assert.ok((await run(next.form, next.plan)).length > 1000, JSON.stringify(change));
  }
});

test("変更履歴を付けないテーマは、公開済みの版でも読める書き方になる", () => {
  const { form, plan } = open();
  plan.look.history.use = false;
  assert.equal(parse(build(form, plan).theme).revisions, undefined);
});
