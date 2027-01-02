import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { strToU8, unzipSync, zipSync } from "fflate";
import { modeOf, setMode } from "../src/bands.ts";
import { build, TEMPLATE } from "../src/build.ts";
import { guess, type Plan } from "../src/guess.ts";
import { diff, patch, readYaml, type Json } from "../src/patch.ts";
import { readForm, type Form } from "../src/read.ts";
import { openZip } from "../src/reopen.ts";
import { frameParts, scratch, STARTS } from "../src/scratch.ts";
import { looksOf, setDesign } from "../src/sections.ts";
import { applyYaml, lineOf } from "../src/yaml.ts";

const root = join(import.meta.dirname, "..");
const begins = await Promise.all(STARTS.map(async (s) => s.builtin ? s : { ...s, yaml: await readFile(join(root, `themes/${s.id}.yaml`), "utf8") }));
const inside = (zip: Uint8Array) => Object.entries(unzipSync(zip)).map(([name, b]) => [name, Buffer.from(b).toString("latin1").replace(/(<dcterms:created[^>]*>)[^<]*/, "$1")]); // zip とブックの時刻は比べない
const MD = `# はじめに\n\n本文\n\n<section class="glossary">\n\n# 用語集\n\n</section>\n`;
async function framed(id = "corporate-blue") {
  const { form, plan } = await scratch(begins.find((b) => b.id === id)!), f = frameParts(plan.look, 1, form.sheets[1]!.colPx.length);
  plan.body = 1; plan.frame = f.frame; plan.parts.push(...f.parts);
  looksOf(plan).glossary = {};
  return { form, plan };
}
async function ok(form: Form, plan: Plan, text: string, md = MD) {
  const r = await applyYaml(form, plan, text, md);
  if ("problems" in r) assert.fail(JSON.stringify(r.problems));
  return r;
}
async function wrong(form: Form, plan: Plan, text: string) {
  const r = await applyYaml(form, plan, text, MD);
  assert.ok("problems" in r, "誤りになるはず");
  return r.problems;
}

test("直さずに読み込むと、どの出発点でも、同じ文字と同じ雛形のまま", async () => {
  for (const b of begins) for (const way of ["portrait", "landscape"] as const) {
    const { form, plan } = await scratch(b, way), kit = build(form, plan), r = await ok(form, plan, kit.theme, "");
    const next = build(r.form, r.plan);
    assert.equal(next.theme, kit.theme, b.id);
    assert.deepEqual(diff(kit.data, next.data).filter((d) => !/^headings,h[456]/.test(String(d.path))), [], b.id);
    assert.deepEqual(inside(next.template), inside(kit.template), b.id);
  }
});

test("YAML を直すと画面の決めごとが変わり、画面で直すとコメントと並びを残して YAML が変わる", async () => {
  const { form, plan } = await framed();
  const text = `# 自分のメモ\nname: 新しい名前 # 社内用\nextends: standard\nexcelTemplate: template.xlsx\n\n# 大きめの見出し\nheadings:\n  h1: { size: 18, fill: "000000" }\n\nsections:\n  glossary:\n    rows: 20 # 空の行も出す\n    headings:\n      h1: { fill: 1F6B5C }\n`;
  const { form: f, plan: p } = await ok(form, plan, text);
  assert.deepEqual([p.name, p.look.headings[0].size, p.look.headings[0].fill, p.sections!.glossary!.rows], ["新しい名前", 18, "000000", 20]);
  const first = build(f, p).theme;
  assert.ok(first.endsWith(text), first); // 直していなければ、1文字も変わらない
  p.look.headings[0].size = 16; setDesign(p.sections!.glossary!, "h2", { color: "B4532A" });
  const next = build(f, p).theme;
  for (const keep of ["# 自分のメモ", "# 社内用", "# 大きめの見出し", "rows: 20 # 空の行も出す", "h1: { size: 16, fill: \"000000\" }"]) assert.ok(next.includes(keep), `${keep}\n${next}`);
  assert.equal((readYaml(next) as { sections: { glossary: { headings: { h2: { color: string } } } } }).sections.glossary.headings.h2.color, "B4532A");
  assert.match(next, /titles:\n  size: 18\n/); // 見出し1に付いてくる項目は、離れたときだけ書く
  assert.ok(!/h3|table:/.test(next), "直していない項目は書き足さない");
  // もう一度読んでも、同じ画面になる
  const again = await ok(f, p, next);
  assert.deepEqual(diff(build(f, p).data, build(again.form, again.plan).data), []);
});

test("ヘッダーフッターの継承、個別、なしを、YAML から変えられる", async () => {
  const { form, plan } = await framed(), head = "name: 名前\nexcelTemplate: template.xlsx\n";
  const at = async (more: string) => (await ok(form, plan, head + more));
  const none = (await at("sections:\n  glossary: { header: false, footer: false, frame: false }\n")).plan;
  assert.equal(modeOf(none, "glossary"), "none");
  const base = await at("cover: { header: default, footer: default }\nsections: { glossary: {} }\n");
  assert.deepEqual([modeOf(base.plan, "cover"), modeOf(base.plan, "glossary")], ["default", "default"]);
  // 文字だけ書けば、枠はデフォルトの写しになり、YAML にも書き足す
  const own = await at("sections:\n  glossary: # 社外秘\n    footer: { left: 社外秘 }\n"), band = own.plan.bands!.glossary!;
  assert.deepEqual([band.mode, band.bars!.footer, own.form.sheets[band.sheet!]!.name], ["own", { left: "社外秘", center: "", right: "" }, "様式 glossary"]);
  assert.equal(own.plan.parts.filter((p) => p.sheet === band.sheet).length, plan.parts.filter((p) => p.sheet === 1).length);
  const text = build(own.form, own.plan).theme;
  assert.match(text, /# 社外秘[\s\S]*frame: 様式 glossary/);
  const again = await ok(own.form, own.plan, text);
  assert.equal(again.plan.bands!.glossary!.sheet, band.sheet);
  assert.equal(build(again.form, again.plan).theme, text);
  // 継承に戻すと、YAML からも消える
  const back = structuredClone(own.plan), f = setMode(own.form, back, "glossary", "default");
  assert.ok(!/frame|footer: \{ left/.test(build(f, back).theme.split("sections:")[1]!));
});

test("誤りは、行と直し方を返す", async () => {
  const { form, plan } = await framed(), head = "name: 名前\nexcelTemplate: template.xlsx\n";
  assert.deepEqual((await wrong(form, plan, `${head}headings:\n  h1:\n    size: 大\n`)).map((p) => p.line), [4]);
  assert.match((await wrong(form, plan, `${head}headings:\n  h1:\n    sise: 12\n`))[0]!.text, /headings\.h1\.sise: この項目はありません/);
  assert.equal((await wrong(form, plan, `${head}headings:\n  h1:\n    sise: 12\n`))[0]!.line, 4);
  assert.deepEqual(await wrong(form, plan, `${head}name: もう一度\n`), [{ line: 2, text: "同じ項目が2回書かれています" }]);
  assert.match((await wrong(form, plan, "name: 名前\n"))[0]!.text, /excelTemplate/);
  assert.match((await wrong(form, plan, `${head}sections:\n  glossary: { frame: ない枠 }\n`))[0]!.text, /書けるのは default、false です/);
  assert.match((await wrong(form, plan, `${head}extends: other.yaml\n`))[0]!.text, /standard か mono/);
  assert.equal((await wrong(form, plan, `${head}headings:\n\th1: 1\n`))[0]!.line, 3);
  assert.ok((await wrong(form, plan, `${head}text: [a\n`)).length);
});

test("様式をインポートしたテーマでも、YAML に書き足せる", async () => {
  const form = readForm(new Uint8Array(await readFile(join(root, "examples/form.xlsx")))), plan = guess(form, "様式"), kit = build(form, plan);
  const r = await ok(form, plan, `${kit.theme}link: { color: FF0000 } # 赤\n`, "");
  const next = build(r.form, r.plan);
  assert.ok(next.theme.includes("link: { color: FF0000 } # 赤"));
  assert.deepEqual(diff(kit.data, next.data).filter((d) => !/^headings,h[456]/.test(String(d.path))), [{ path: ["link"], to: { color: "FF0000" } }]);
  assert.deepEqual(inside(next.template), inside(kit.template));
});

test("エクスポートして開き直しても、コメントが残る", async () => {
  const { form, plan } = await framed(), r = await ok(form, plan, build(form, plan).theme.replace("extends:", "# ここを変える\nextends:")), kit = build(r.form, r.plan);
  const d = await openZip(zipSync({ "theme.yaml": strToU8(kit.theme), [TEMPLATE]: kit.template, "sample.md": strToU8(kit.sample) }), begins);
  assert.equal(build(d.form, d.plan).theme, kit.theme);
  d.plan.look.size = 11;
  assert.match(build(d.form, d.plan).theme, /# ここを変える\n[\s\S]*size: 11/);
});

test("違うところだけを書き込む", () => {
  const a: Json = { x: 1, m: { a: 1, b: 2 } };
  assert.equal(patch("x: 1 # 一\nm: {a: 1, b: 2}\n", a, { x: 2, m: { a: 1 }, n: { fill: "000000" } }), 'x: 2 # 一\nm: { a: 1 }\nn:\n  fill: "000000"\n');
  assert.equal(patch("m: null\n", {}, { m: { a: 1 } }), "m:\n  a: 1\n");
  assert.equal(lineOf("a: 1\nb:\n  c:\n    d: 1\n", ["b", "c", "x"]), 2);
});

test("囲みの見た目と、左の列の見出しは、YAML に書いたまま残り、画面で直しても消えない", async () => {
  const { form, plan } = await framed();
  const text = `name: 名前\nextends: standard\nexcelTemplate: template.xlsx\ntable: { head: both }\n\n# 左の列を見出しにする\nblocks:\n  profile:\n    table: { head: left } # 画面の一覧\n\nsections:\n  glossary: {}\n`;
  const { form: f, plan: p } = await ok(form, plan, text), first = build(f, p).theme;
  assert.ok(first.endsWith(text), first);
  p.look.table.headFill = "FFF2CC";
  const next = build(f, p).theme, again = await ok(f, p, next), data = readYaml(next) as { table: Json; blocks: Json };
  assert.ok(next.includes("# 左の列を見出しにする\nblocks:\n  profile:\n    table: { head: left } # 画面の一覧\n"), next);
  assert.deepEqual(data.table, { head: "both", headFill: "FFF2CC" });
  assert.equal(build(again.form, again.plan).theme, next);
  assert.deepEqual((await wrong(form, plan, text.replace("left }", "right }"))).map((x) => x.line), [8]);
});
