import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { strToU8, zipSync } from "fflate";
import { build } from "../src/build.ts";
import { toFile } from "../src/draft.ts";
import { openZip } from "../src/reopen.ts";
import { scratch, STARTS } from "../src/scratch.ts";
import { looksOf } from "../src/sections.ts";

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
