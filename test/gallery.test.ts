import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { strFromU8, unzipSync } from "fflate";
import { parse } from "yaml";
import { convert } from "../masugrid/src/index.ts";
import { build, TEMPLATE } from "../src/build.ts";
import { galleryEntry, nameProblem, submitUrl } from "../src/gallery.ts";
import { guess, type Plan } from "../src/guess.ts";
import { cellText, readForm, type Form } from "../src/read.ts";
import { same, startFrom } from "../src/reopen.ts";
import { frameParts, recolor, scratch, STARTS, turn } from "../src/scratch.ts";

const root = join(import.meta.dirname, "..");
const from = async (id: string) => {
  const s = STARTS.find((x) => x.id === id)!;
  return scratch({ ...s, ...(s.builtin ? {} : { yaml: await readFile(join(root, `themes/${id}.yaml`), "utf8") }) });
};
/** 投稿するものを作り、ほかのファイルなしで変換できることを確かめる */
const entry = async (form: Form, plan: Plan) => {
  const e = galleryEntry(form, plan, build(form, plan), "見本のテーマ"), own = parse(e.yaml, { schema: "failsafe" }) as Record<string, any>;
  assert.ok(["standard", "mono"].includes(own.extends) && own.excelTemplate === (e.template && TEMPLATE) && own.name === "見本のテーマ");
  await convert("---\ntitle: 題\n---\n\n# 章\n\n本文\n", { theme: "theme.yaml", loadFile: async (path) => { if (e.template && path === TEMPLATE) return e.template; assert.equal(path, "theme.yaml"); return new TextEncoder().encode(e.yaml); } });
  return { ...e, own };
};

test("どの出発点からも、そのままで使えるテーマになる", async () => {
  for (const { id } of STARTS) {
    const { form, plan } = await from(id), { left, own, template } = await entry(form, plan);
    assert.deepEqual([left, Boolean(template)], [[], id === "blank"], id); // 決まった組み方にない表紙だけ、雛形が要る
    recolor(plan, "0B6E4F");
    const green = await entry(form, plan);
    assert.ok(green.yaml.includes("0B6E4F"), id);
    if (!green.template) assert.equal(green.own.cover?.layout, own.cover?.layout, id);
    const side = turn(form, plan, "landscape");
    assert.equal((await entry(side, plan)).own.page.orientation, "landscape", id);
  }
});

test("表紙や枠を編集したテーマは、雛形も送り、書いた文字を全部挙げる。始め直しても同じものになる", async () => {
  const { form, plan } = await from("formal"), at = { sheet: 0, x: 60, y: 420, width: 200, height: 40 };
  plan.parts = plan.parts.filter((p) => p.kind !== "stamps");
  plan.parts.push(
    { ...at, id: "a", kind: "text", text: "社外秘の写し", font: {}, h: "left", v: "center", fill: null, border: {} },
    { ...at, id: "b", y: 480, kind: "text", text: "{{system}}", font: {}, h: "left", v: "center", fill: null, border: {} },
    { ...at, id: "c", y: 540, kind: "stamps", names: ["部長", "課長"], dated: false, font: {}, fill: null, edge: { line: "thin", color: "000000" } },
  );
  const f = frameParts(plan.look, 1, form.sheets[1]!.colPx.length);
  plan.body = 1; plan.frame = f.frame; plan.parts.push(...f.parts);
  const { left, words, own, yaml, template, images } = await entry(form, plan), said = words.map(([where, t]) => `${where}: ${t}`);
  assert.deepEqual([left, images], [[], []]);
  for (const t of ["表紙: 社外秘の写し", "表紙: 部長", "表紙: 課長"]) assert.ok(said.includes(t), said.join("\n"));
  assert.ok(!said.some((t) => t.includes("{{")), said.join("\n"));
  assert.ok("header" in own);

  const start = { id: "x", name: "見本", note: "", yaml, template }, again = await startFrom(start, STARTS, "portrait");
  assert.equal(again.plan.name, "見本 をもとにしたテーマ");
  assert.ok(again.plan.base && same(readForm(build(again.form, again.plan).template), readForm(template!)));
  assert.equal((await startFrom(start, STARTS, "landscape")).form.sheets[0]!.orientation, "landscape");
});

test("ヘッダーに書いた文字は、公開されるものに挙げる", async () => {
  const { form, plan } = await from("standard");
  plan.bars!.footer.left = "架空商事株式会社";
  plan.sections = { glossary: { title: "架空商事の用語" } };
  plan.bands = { glossary: { mode: "own", bars: { header: { left: "社内用", center: "", right: "" }, footer: { left: "", center: "", right: "" } } } };
  assert.deepEqual((await entry(form, plan)).words, [["フッター", "架空商事株式会社"], ["セクションの名前", "glossary"], ["「glossary」のタイトル", "架空商事の用語"], ["「glossary」のヘッダー", "社内用"]]);
});

test("取り込んだ様式は、表紙とページ枠が含まれないことを示し、様式の文字を残さない", async () => {
  const form = readForm(new Uint8Array(await readFile(join(root, "examples/form.xlsx")))), plan = guess(form, "画面設計書");
  const { left, needs, words, yaml, template } = await entry(form, plan);
  assert.equal(template, undefined);
  for (const sheet of [form.sheets[plan.cover]!, form.sheets[plan.body]!]) assert.ok(left.some((x) => x.includes(`「${sheet.name}」`)));
  assert.ok(needs.length && words.some(([label]) => label === "変更履歴の列"));
  assert.ok(!yaml.includes("画面設計書"));
});

test("ギャラリーに出せない名前は、理由を返す", () => {
  assert.equal(nameProblem("淡い緑"), undefined);
  for (const name of ["", " ", "Corporate Blue をもとにしたテーマ", "modern"]) assert.ok(nameProblem(name), name);
  const url = new URL(submitUrl("name: 緑 #1\n")!);
  assert.equal(url.search, "");
  assert.equal(decodeURIComponent(url.hash), "#theme=name: 緑 #1\n");
  const bytes = Uint8Array.from({ length: 700 }, (_, i) => i % 256), sent = /&template=([\w-]+)$/.exec(submitUrl("name: a", bytes)!)![1]!;
  assert.deepEqual(new Uint8Array(Buffer.from(sent, "base64url")), bytes);
  assert.equal(submitUrl("name: a", new Uint8Array(700_000)), undefined); // 長すぎて、ブラウザーが開けない
});

test("取り込んだ様式も、選べば表紙と枠の雛形を送る。残る文字を全部挙げ、ファイル名は残さない", async () => {
  const form = readForm(new Uint8Array(await readFile(join(root, "examples/form.xlsx")))), plan = guess(form, "画面設計書");
  form.sheets[plan.body]!.header = '&L&"ＭＳ ゴシック,標準"架空工業 社内限り&R&P / &N';
  const { left, words, yaml, template, images } = galleryEntry(form, plan, build(form, plan), "見本のテーマ", true), said = words.map(([where, t]) => `${where}: ${t}`);
  assert.deepEqual([left, images], [[], []]);
  assert.ok(same(readForm(template!), readForm(build(form, plan).template)));
  for (const t of ["表紙: 社外秘", "表紙: 架空工業株式会社", "ヘッダーフッターの枠: プロジェクト名"]) assert.ok(said.includes(t), said.join("\n"));
  const all = readForm(template!).sheets.flatMap((s) => [...s.cells.values()].map((c) => cellText(c.value)));
  for (const t of all.filter((v) => v.replace(/\{\{[^}]*\}\}/g, "").trim())) assert.ok(words.some(([, w]) => t.includes(w)), t);
  for (const part of [yaml, ...Object.values(unzipSync(template!)).map((d) => strFromU8(d))]) assert.ok(!part.includes("画面設計書"));
  const logo = new Uint8Array(await readFile(join(root, "masugrid/examples/images/screen.png")));
  const drawn = { ...plan, parts: [...plan.parts, { id: "logo", sheet: plan.cover, kind: "image" as const, x: 40, y: 40, width: 60, height: 60, data: logo, ext: "png" as const, alt: "会社のロゴ" }] };
  const shown = galleryEntry(form, drawn, build(form, drawn), "見本のテーマ", true);
  assert.equal(shown.images.length, 1);
  assert.ok(shown.words.some(([where, t]) => where === "表紙の画像の説明" && t === "会社のロゴ"));
  assert.match(submitUrl(yaml, undefined, true)!, /&bare=form$/);
  await convert("---\ntitle: 題\n---\n\n# 章\n\n本文\n", { theme: "theme.yaml", loadFile: async (path) => (path === TEMPLATE ? template! : new TextEncoder().encode(yaml)) });
});
