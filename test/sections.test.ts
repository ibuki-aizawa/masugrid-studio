import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { strToU8, zipSync } from "fflate";
import { build } from "../src/build.ts";
import { toFile } from "../src/draft.ts";
import { openZip } from "../src/reopen.ts";
import { scratch, STARTS } from "../src/scratch.ts";
import { designsOf, dropSection, looksOf, moveSection, places, setDesign, writeToc, type SectionLook } from "../src/sections.ts";

const root = join(import.meta.dirname, "..");
const begins = await Promise.all(STARTS.map(async (s) => s.builtin ? s : { ...s, yaml: await readFile(join(root, `themes/${s.id}.yaml`), "utf8") }));

test("セクションの設定は、ドラフトとテーマの zip のどちらから開いても残る", async () => {
  for (const start of begins) {
    const { form, plan } = await scratch(start);
    Object.assign(looksOf(plan), { screen: { title: "画面定義", columns: [{ label: "桁数", width: 3, align: "right" }], table: { headFill: "E2EFDA" } }, glossary: { numbering: false } });
    const draft = { form, plan, manual: {}, source: "", step: "cover" as const, sheet: 0 };
    assert.deepEqual((await openZip(toFile(draft), begins)).plan.sections, plan.sections, start.id);
    const kit = build(form, plan);
    const again = await openZip(zipSync({ "a/theme.yaml": strToU8(kit.theme), "a/template.xlsx": kit.template, "a/sample.md": strToU8(kit.sample) }), begins);
    assert.equal(build(again.form, again.plan).theme, kit.theme, start.id);
    assert.match(kit.theme, /screen:/);
  }
});

test("セクションのデザインは、変えた項目だけをテーマに書き、デフォルトに戻すと消える", async () => {
  const { form, plan } = await scratch(begins[0]!), look: SectionLook = looksOf(plan).screen = {};
  setDesign(look, "h1", { size: 20 }); setDesign(look, "h1", { fill: null }); setDesign(look, "body", { color: "333333" }); setDesign(look, "table", { sides: false });
  assert.deepEqual(look, { headings: { h1: { size: 20, fill: null } }, text: { color: "333333" }, table: { sides: false } });
  const sections = build(form, plan).data.sections as Record<string, unknown>;
  assert.deepEqual(sections.screen, look);
  for (const d of designsOf("screen")) setDesign(look, d);
  assert.deepEqual(look, {});
});

test("目次を原稿に書き出すと、前に置くセクションの次に入り、動かしたり消したりできる", () => {
  const md = '# 設計書\n\n<section class="glossary">\n\n## 用語集\n\n内容\n\n</section>\n\n## はじめに\n\n本文\n', made = writeToc(md), p = places(made.md).find((p) => p.name === "toc")!;
  assert.equal(p.from, made.line);
  assert.ok(made.md.indexOf("glossary") < made.md.indexOf("{{ toc }}") && made.md.indexOf("{{ toc }}") < made.md.indexOf("## はじめに"));
  assert.equal(dropSection(made.md, p), md);
  assert.ok(moveSection(made.md, p, 1)!.md.indexOf("本文") < moveSection(made.md, p, 1)!.md.indexOf("{{ toc }}"));
});
