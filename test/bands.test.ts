import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { strToU8, zipSync } from "fflate";
import { parse } from "yaml";
import { convert } from "../masugrid/src/index.ts";
import { readSheets } from "../masugrid/web/preview.ts";
import { barsOf, carryBands, dropBand, frameFor, modeOf, readBar, setFrame, setMode } from "../src/bands.ts";
import { build, TEMPLATE, type Kit } from "../src/build.ts";
import { guess, items, type Plan } from "../src/guess.ts";
import { cellText, readForm, type Form } from "../src/read.ts";
import { openZip, same } from "../src/reopen.ts";
import { frameParts, scratch, STARTS, turn } from "../src/scratch.ts";

const root = join(import.meta.dirname, "..");
const begins = await Promise.all(STARTS.map(async (s) => s.builtin ? s : { ...s, yaml: await readFile(join(root, `themes/${s.id}.yaml`), "utf8") }));
const files = (k: Kit) => ({ "theme.yaml": strToU8(k.theme), [TEMPLATE]: k.template, "sample.md": strToU8(k.sample) });
const MD = `---\ntitle: 題名\ndocument_id: D-1\nversion: 1.0\n---\n\n# はじめに\n\n本文\n\n<section class="glossary">\n\n# 用語集\n\n| 用語 | 意味 |\n| --- | --- |\n| A | B |\n\n</section>\n\n<section class="appendix">\n\n# 別紙\n\n文章\n\n</section>\n`;
async function made(form: Form, plan: Plan) {
  const kit = build(form, plan), warnings: string[] = [];
  const xlsx = await convert(MD, { theme: "theme.yaml", onWarning: (m) => warnings.push(m), loadFile: async (p) => (p.endsWith("theme.yaml") ? strToU8(kit.theme) : kit.template) });
  const list = readSheets(xlsx).map((s) => ({ name: s.name, head: s.header, foot: s.footer, top: [...s.cells].filter(([k]) => Number(k.split(",")[0]) < 3).map(([, c]) => cellText(c.value)).filter(Boolean) }));
  const sheets = { get: (name: string) => list.find((s) => s.name.endsWith(name)) && (({ name: _, ...s }) => s)(list.find((s) => s.name.endsWith(name))!) }; // 章のシートの名前には、番号が付く
  return { kit, sheets, warnings };
}
/** デフォルトの枠を付けたテーマ */
async function framed(id = "corporate-blue") {
  const { form, plan } = await scratch(begins.find((b) => b.id === id)!), f = frameParts(plan.look, 1, form.sheets[1]!.colPx.length);
  plan.body = 1; plan.frame = f.frame; plan.parts.push(...f.parts); plan.bars!.header = { left: "", center: "", right: "" };
  return { form, plan };
}

test("何も決めなければ継承で、表紙だけは付けない。theme.yaml にも書かない", async () => {
  const { form, plan } = await framed();
  assert.deepEqual([modeOf(plan, "glossary"), modeOf(plan, "toc"), modeOf(plan, "cover")], ["default", "default", "none"]);
  const { kit, sheets } = await made(form, plan);
  assert.ok(!/default|frame/.test(kit.theme) && parse(kit.theme).cover === undefined);
  assert.deepEqual(sheets.get("用語集")!.top, sheets.get("別紙")!.top);
  assert.equal(sheets.get("表紙")!.head, undefined);
});

test("個別にすると、デフォルトの写しから始まり、そのセクションだけが変わる", async () => {
  let { form, plan } = await framed();
  plan.bars!.footer.center = "{{page}} / {{pages}}";
  form = setMode(form, plan, "glossary", "own");
  const own = frameFor(plan, "glossary")!, same1 = await made(form, plan);
  assert.equal(own.sheet, 2);
  assert.deepEqual(same1.sheets.get("用語集"), same1.sheets.get("別紙"));
  const head = plan.parts.find((p) => p.sheet === own.sheet && p.kind === "text" && p.text === "{{title}}")!;
  assert.ok(head.kind === "text"); head.text = "用語集の枠";
  plan.bands!.glossary!.bars!.footer = { left: "社外秘", center: "", right: "{{page}}" };
  const { kit, sheets } = await made(form, plan);
  assert.ok(sheets.get("用語集")!.top.includes("用語集の枠") && !sheets.get("用語集")!.top.includes("題名"));
  assert.ok(sheets.get("別紙")!.top.includes("題名"));
  assert.match(sheets.get("用語集")!.foot!, /社外秘.*&P/); assert.match(sheets.get("別紙")!.foot!, /&P \/ &N/);
  assert.equal(parse(kit.theme).sections.glossary.frame, "様式 glossary");
  // 継承に戻しても、個別の中身は残る
  form = setMode(form, plan, "glossary", "default");
  assert.ok(!build(form, plan).theme.includes("社外秘"));
  form = setMode(form, plan, "glossary", "own");
  assert.equal(build(form, plan).theme, kit.theme);
});

test("付けないことも、枠だけを外すことも、枠のないテーマに枠を足すこともできる", async () => {
  let { form, plan } = await framed();
  form = setMode(form, plan, "glossary", "none");
  form = setMode(form, plan, "appendix", "own"); form = setFrame(form, plan, "appendix", false);
  plan.bands!.appendix!.bars!.header.left = "別紙の上";
  const a = await made(form, plan);
  assert.ok(!a.sheets.get("用語集")!.top.includes("題名") && !a.sheets.get("用語集")!.head && !a.sheets.get("用語集")!.foot);
  assert.ok(!a.sheets.get("別紙")!.top.includes("題名")); assert.match(a.sheets.get("別紙")!.head!, /別紙の上/);
  let b = await scratch(begins[0]!);
  b.form = setMode(b.form, b.plan, "glossary", "own"); b.form = setFrame(b.form, b.plan, "glossary", true);
  const c = await made(b.form, b.plan);
  assert.ok(c.sheets.get("用語集")!.top.includes("題名") && !c.sheets.get("別紙")!.top.includes("題名"));
  const again = await openZip(zipSync(files(c.kit)), begins), kit2 = build(again.form, again.plan);
  assert.equal(again.plan.body, -1); assert.equal(kit2.theme, c.kit.theme); assert.ok(same(readForm(kit2.template), readForm(c.kit.template)));
});

test("表紙は、継承にするとデフォルトの枠と文字が付き、個別にすると文字だけを持つ", async () => {
  let { form, plan } = await framed("minimal");
  plan.bars!.footer.center = "{{page}}";
  form = setMode(form, plan, "cover", "default");
  const a = await made(form, plan);
  assert.match(a.sheets.get("表紙")!.foot!, /&P/); assert.ok(a.sheets.get("表紙")!.top.includes("D-1"));
  form = setMode(form, plan, "cover", "own");
  plan.bands!.cover!.bars!.footer.center = "表紙の下";
  const b = await made(form, plan);
  assert.match(b.sheets.get("表紙")!.foot!, /表紙の下/); assert.ok(!b.sheets.get("表紙")!.top.includes("D-1"));
});

test("エクスポートした zip から、セクションごとのヘッダーフッターも戻る", async () => {
  for (const start of begins) {
    let { form, plan } = await framed(start.id);
    form = setMode(form, plan, "glossary", "own"); form = setMode(form, plan, "toc", "none"); form = setMode(form, plan, "cover", "default"); form = setMode(form, plan, "appendix", "own"); form = setFrame(form, plan, "appendix", false);
    const kit = build(form, plan), again = await openZip(zipSync(files(kit)), begins), kit2 = build(again.form, again.plan);
    assert.ok(again.plan.base, start.id);
    assert.equal(kit2.theme, kit.theme, start.id); assert.ok(same(readForm(kit2.template), readForm(kit.template)), start.id);
    assert.deepEqual(["glossary", "toc", "cover", "appendix", "x"].map((n) => modeOf(again.plan, n)), ["own", "none", "default", "own", "default"]);
  }
});

test("インポートした様式でも、セクションごとの枠を持てる", async () => {
  const example = readForm(new Uint8Array(await readFile(join(root, "examples/form.xlsx")))), plan = guess(example, "設計書");
  assert.deepEqual(readBar('&L&"ＭＳ ゴシック,標準"&9 左&C&P / &N&R&K00FF00R&&D'), { left: "左", center: "{{page}} / {{pages}}", right: "R&D" });
  let form = setMode(example, plan, "glossary", "own");
  const own = frameFor(plan, "glossary")!, mine = items(form, plan, own.sheet);
  assert.equal(mine.length, items(form, plan, plan.body).length);
  assert.deepEqual(plan.bands!.glossary!.bars, barsOf(form, plan));
  const at = mine.find((i) => i.text && !/\{\{/.test(plan.texts[i.id] ?? i.text))!;
  plan.texts[at.id] = "用語集だけの文字";
  const { kit, sheets } = await made(form, plan);
  assert.ok(sheets.get("用語集")!.top.includes("用語集だけの文字") && !sheets.get("別紙")!.top.includes("用語集だけの文字"));
  const again = await openZip(zipSync(files(kit)), begins), kit2 = build(again.form, again.plan);
  assert.equal(kit2.theme, kit.theme); assert.ok(same(readForm(kit2.template), readForm(kit.template)));
});

test("用紙の向きとテーマを替えても、セクションごとのヘッダーフッターは残る", async () => {
  let { form, plan } = await framed();
  form = setMode(form, plan, "glossary", "own");
  plan.bands!.glossary!.bars!.footer.left = "社外秘";
  form = turn(form, plan, "landscape");
  const a = await made(form, plan);
  assert.ok(a.sheets.get("用語集")!.top.includes("題名")); assert.match(a.sheets.get("用語集")!.foot!, /社外秘/);
  const next = await framed("modern");
  next.form = carryBands(next.form, next.plan, plan.bands);
  const b = await made(next.form, next.plan);
  assert.ok(b.sheets.get("用語集")!.top.includes("題名")); assert.match(b.sheets.get("用語集")!.foot!, /社外秘/);
  dropBand(next.plan, "glossary");
  assert.ok(!build(next.form, next.plan).theme.includes("社外秘"));
});
