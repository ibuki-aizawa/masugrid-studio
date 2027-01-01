import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { strToU8, unzipSync, zipSync } from "fflate";
import { SpecError } from "../masugrid/src/index.ts";
import { build } from "../src/build.ts";
import { fromFile, sound, toFile, type Draft } from "../src/draft.ts";
import { guess } from "../src/guess.ts";
import { partId, skipIds, type ImagePart } from "../src/parts.ts";
import { readForm } from "../src/read.ts";
import { scratch, STARTS } from "../src/scratch.ts";

const example = new Uint8Array(await readFile(join(import.meta.dirname, "../examples/form.xlsx")));
const logo = (id: string): ImagePart => ({ id, sheet: 0, kind: "image", x: 40, y: 600, width: 80, height: 40, data: Uint8Array.of(137, 80, 78, 71, 1, 2, 3), ext: "png", alt: "ロゴ" });
const imported = (): Draft => { const form = readForm(example); return { form, plan: guess(form, "画面設計書"), manual: { a: "直した", b: null }, own: "# 見本", source: "画面設計書.xlsx を取り込みました", step: "look", sheet: 0 }; };
const made = async (): Promise<Draft> => ({ ...await scratch(STARTS.find((s) => s.id === "blank")!), manual: {}, source: "白紙から作っています", step: "cover", sheet: 0 });

test("作りかけをファイルにして読み戻すと、同じ中身と同じテーマになる", async () => {
  for (const draft of [imported(), await made()]) {
    draft.plan.parts.push(logo("p1"));
    const again = fromFile(toFile(draft));
    assert.deepEqual(again, draft);
    assert.ok(sound(structuredClone(draft))); // ブラウザーの中には、この形で置く
    const a = build(draft.form, draft.plan), b = build(again.form, again.plan);
    assert.deepEqual([b.theme, b.sample, b.lost], [a.theme, a.sample, a.lost]);
  }
});

test("読み戻したあとに足す部品の id は、前の部品と重ならない", () => {
  skipIds([logo("p900"), logo("p12"), logo("ほかの名前")]);
  assert.equal(partId(), "p901");
  skipIds([logo("p3")]);
  assert.equal(partId(), "p902");
});

test("作りかけではないファイルは、理由を付けて断る", async () => {
  const draft = await made(), zip = (json: unknown) => zipSync({ "draft.json": strToU8(JSON.stringify(json)) });
  const why = (data: Uint8Array, pattern: RegExp) => assert.throws(() => fromFile(data), (e) => e instanceof SpecError && pattern.test(e.message));
  why(strToU8("ただの文字"), /zip を読めません/);
  why(example, /作りかけのファイルではありません/);
  why(zipSync({ "画面設計書/theme.yaml": strToU8("") }), /書き出したテーマの zip/);
  why(zip({ app: "ほかの道具", version: 1, draft }), /作りかけのファイルではありません/);
  why(zip({ app: "masugrid-studio", version: 99, draft }), /新しい版/);
  why(zip({ app: "masugrid-studio", version: 1, draft: { ...draft, form: { sheets: [] } } }), /壊れています/);
  why(zip({ app: "masugrid-studio", version: 1, draft: { a: { $file: "files/0" } } }), /壊れています/);
});

test("展開されたフォルダーを圧縮し直した zip も開ける", async () => {
  const draft = await made();
  draft.plan.parts.push(logo("p1"));
  const inner = unzipSync(toFile(draft));
  const again = zipSync({ ...Object.fromEntries(Object.entries(inner).map(([n, data]) => [`白紙-作りかけ/${n}`, data])), "__MACOSX/白紙-作りかけ/._draft.json": strToU8("x") });
  assert.deepEqual(fromFile(again), draft);
});

test("ファイルを選ぶ画面で、入口は作りかけを、メニューは作りかけと様式を選べる", async () => {
  const html = await readFile(join(import.meta.dirname, "../web/index.html"), "utf8");
  const accept = (id: string) => html.match(new RegExp(`id="${id}" accept="([^"]+)"`))![1]!.split(",");
  assert.ok(accept("draft-picker").includes(".zip"));
  assert.ok([".zip", ".xlsx"].every((e) => accept("any-picker").includes(e)));
});
