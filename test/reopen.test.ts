import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { strToU8, zipSync } from "fflate";
import { SpecError } from "../masugrid/src/index.ts";
import { setMode } from "../src/bands.ts";
import { build, type Kit } from "../src/build.ts";
import { toFile } from "../src/draft.ts";
import { guess, hasOriginal } from "../src/guess.ts";
import { readForm } from "../src/read.ts";
import { openZip, same } from "../src/reopen.ts";
import { frameParts, scratch, STARTS } from "../src/scratch.ts";

const root = join(import.meta.dirname, "..");
const begins = await Promise.all(STARTS.map(async (s) => s.builtin ? s : { ...s, yaml: await readFile(join(root, `themes/${s.id}.yaml`), "utf8") }));
const files = (k: Kit, dir = "テーマ/") => ({ [`${dir}theme.yaml`]: strToU8(k.theme), [`${dir}template.xlsx`]: k.template, [`${dir}sample.md`]: strToU8(k.sample) });
const example = readForm(new Uint8Array(await readFile(join(root, "examples/form.xlsx"))));

test("新規作成したテーマは、エクスポートした zip から、パーツを編集できる形に戻る", async () => {
  for (const orientation of ["portrait", "landscape"] as const) for (const start of begins) for (const framed of [false, true]) {
    const { form, plan } = await scratch(start, orientation);
    if (framed) {
      const f = frameParts(plan.look, 1, form.sheets[1]!.colPx.length);
      plan.body = 1; plan.frame = f.frame; plan.parts.push(...f.parts);
    }
    const kit = build(form, plan), again = await openZip(zipSync(files(kit)), begins), kit2 = build(again.form, again.plan), at = `${start.id} ${orientation} ${framed}`;
    assert.ok(again.plan.base && !again.plan.more && again.plan.parts.length >= plan.parts.length, at);
    assert.equal(kit2.theme, kit.theme, at);
    assert.ok(same(readForm(kit2.template), readForm(kit.template)), at);
    assert.equal(again.own, undefined, at);
  }
});

test("インポートした様式のテーマも開ける。元の様式は無いので、比較はしない", async () => {
  const plan = guess(example, "画面設計書"), kit = build(example, plan);
  const again = await openZip(zipSync({ ...files(kit), "テーマ/sample.md": strToU8("# 直した原稿") }), begins), kit2 = build(again.form, again.plan);
  assert.ok(hasOriginal(plan) && !hasOriginal(again.plan));
  assert.equal(kit2.theme, kit.theme);
  assert.ok(same(readForm(kit2.template), readForm(kit.template)));
  assert.equal(again.own, "# 直した原稿");
});

test("ドラフトの zip も、展開して圧縮し直したテーマの zip も、同じ入口で開ける", async () => {
  const { form, plan } = await scratch(begins[0]!), draft = { form, plan, manual: {}, source: "白紙から新規作成しました", step: "cover" as const, sheet: 0 };
  assert.deepEqual(await openZip(toFile(draft), begins), draft);
  const kit = build(form, plan);
  for (const dir of ["", "別の名前/"]) assert.equal((await openZip(zipSync({ ...files(kit, dir), [`__MACOSX/${dir}._theme.yaml`]: strToU8("x") }), begins)).plan.name, plan.name);
});

test("壊れたテーマの zip は、理由を付けて断る", async () => {
  const kit = build(...Object.values(await scratch(begins[0]!)) as Parameters<typeof build>), all = files(kit, "");
  const why = (zip: Record<string, Uint8Array>, pattern: RegExp) => assert.rejects(openZip(zipSync(zip), begins), (e) => e instanceof SpecError && pattern.test(e.message));
  await why({ "theme.yaml": all["theme.yaml"]! }, /template\.xlsx がありません/);
  await why({ ...all, "theme.yaml": strToU8("- a\n- b") }, /theme\.yaml を読み込めません/);
  await assert.rejects(openZip(strToU8("ただの文字"), begins), /zip を読み込めません/);
});
test("本文の枠線は、{{body}} の行に入り、エクスポートした zip から戻る。セクションだけの枠では、別に決められる", async () => {
  const { form, plan } = await scratch(begins[0]!, "portrait"), f = frameParts(plan.look, 1, form.sheets[1]!.colPx.length), line = { line: "medium", color: "1F5FA8" } as const, thin = { line: "thin", color: "888888" } as const;
  plan.body = 1; plan.frame = f.frame; plan.parts.push(...f.parts);
  const plain = build(form, plan);
  plan.sides = { 1: { left: line, right: line, bottom: line } };
  const own = setMode(form, plan, "design", "own"), at = plan.bands!.design!.sheet!;
  assert.deepEqual(plan.sides[at], plan.sides[1]);
  plan.sides[at] = { left: thin, right: thin };
  const kit = build(own, plan), again = await openZip(zipSync(files(kit)), begins), kit2 = build(again.form, again.plan);
  assert.ok(again.plan.base);
  assert.ok(!same(readForm(plain.template), readForm(kit.template)));
  assert.ok(same(readForm(kit2.template), readForm(kit.template)));
  assert.deepEqual(again.plan.sides?.[1], { left: line, right: line, bottom: line });
  assert.deepEqual(again.plan.sides?.[again.plan.bands!.design!.sheet!], { left: thin, right: thin, bottom: undefined });
});
