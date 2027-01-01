import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { parse } from "yaml";
import { convert } from "../masugrid/src/index.ts";
import { build } from "../src/build.ts";
import { galleryEntry, nameProblem, submitUrl } from "../src/gallery.ts";
import { guess, type Plan } from "../src/guess.ts";
import { readForm, type Form } from "../src/read.ts";
import { recolor, scratch, STARTS, turn } from "../src/scratch.ts";

const root = join(import.meta.dirname, "..");
const from = async (id: string) => {
  const s = STARTS.find((x) => x.id === id)!;
  return scratch({ ...s, ...(s.builtin ? {} : { yaml: await readFile(join(root, `themes/${id}.yaml`), "utf8") }) });
};
/** 投稿する YAML を作り、ほかのファイルなしで変換できることを確かめる */
const entry = async (form: Form, plan: Plan) => {
  const e = galleryEntry(form, plan, build(form, plan).data, "見本のテーマ"), own = parse(e.yaml, { schema: "failsafe" }) as Record<string, any>;
  assert.ok(["standard", "mono"].includes(own.extends) && !("excelTemplate" in own) && own.name === "見本のテーマ");
  await convert("---\ntitle: 題\n---\n\n# 章\n\n本文\n", { theme: "theme.yaml", loadFile: async (path) => { assert.equal(path, "theme.yaml"); return new TextEncoder().encode(e.yaml); } });
  return { ...e, own };
};

test("どの出発点からも、YAML だけで使えるテーマになる", async () => {
  for (const { id } of STARTS) {
    const { form, plan } = await from(id), { left, own } = await entry(form, plan);
    if (id !== "blank") assert.deepEqual(left, [], id);
    recolor(plan, "0B6E4F");
    const green = await entry(form, plan);
    assert.ok(green.yaml.includes("0B6E4F"), id);
    assert.equal(green.own.cover?.layout, own.cover?.layout, id);
    const side = turn(form, plan, "landscape");
    assert.equal((await entry(side, plan)).own.page.orientation, "landscape", id);
  }
});

test("含まれない表紙のパーツを、1つずつ挙げる", async () => {
  const { form, plan } = await from("formal"), at = { sheet: 0, x: 60, y: 420, width: 200, height: 40 };
  plan.parts = plan.parts.filter((p) => p.kind !== "stamps");
  plan.parts.push(
    { ...at, id: "a", kind: "text", text: "社外秘の写し", font: {}, h: "left", v: "center", fill: null, border: {} },
    { ...at, id: "b", y: 480, kind: "text", text: "{{system}}", font: {}, h: "left", v: "center", fill: null, border: {} },
    { ...at, id: "c", y: 540, kind: "stamps", names: ["部長", "課長"], dated: false, font: {}, fill: null, edge: { line: "thin", color: "000000" } },
  );
  const { left, words, own, yaml } = await entry(form, plan);
  assert.ok(left.includes("表紙のテキスト「社外秘の写し」") && left.some((x) => x.startsWith("表紙の変数「")) && left.at(-1)!.startsWith("表紙のレイアウト"), left.join("\n"));
  assert.ok(!yaml.includes("社外秘"));
  assert.deepEqual(own.cover.approval, ["部長", "課長"]);
  assert.deepEqual(words, [["押印欄", "部長、課長"]]);
});

test("ヘッダーに書いた文字は、公開されるものに挙げる", async () => {
  const { form, plan } = await from("standard");
  plan.bars!.footer.left = "架空商事株式会社";
  assert.deepEqual((await entry(form, plan)).words, [["フッター", "架空商事株式会社"]]);
});

test("取り込んだ様式は、表紙とページ枠が含まれないことを示し、様式の文字を残さない", async () => {
  const form = readForm(new Uint8Array(await readFile(join(root, "examples/form.xlsx")))), plan = guess(form, "画面設計書");
  const { left, needs, words, yaml } = await entry(form, plan);
  for (const sheet of [form.sheets[plan.cover]!, form.sheets[plan.body]!]) assert.ok(left.some((x) => x.includes(`「${sheet.name}」`)));
  assert.ok(needs.length && words.some(([label]) => label === "変更履歴の列"));
  assert.ok(!yaml.includes("画面設計書"));
});

test("ギャラリーに出せない名前は、理由を返す", () => {
  assert.equal(nameProblem("淡い緑"), undefined);
  for (const name of ["", " ", "Corporate Blue をもとにしたテーマ", "modern"]) assert.ok(nameProblem(name), name);
  const url = new URL(submitUrl("name: 緑 #1\n"));
  assert.equal(url.search, "");
  assert.equal(decodeURIComponent(url.hash), "#theme=name: 緑 #1\n");
});
