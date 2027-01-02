import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { test } from "node:test";
import { strFromU8, unzipSync } from "fflate";
import { convert } from "../masugrid/src/index.ts";
import { build, TEMPLATE } from "../src/build.ts";
import { guess, items, type Plan } from "../src/guess.ts";
import { byStudio } from "../src/manuscript.ts";
import { areaOf, current, expand, freeSpot, lift, overlap, pagePx, type TextPart } from "../src/parts.ts";
import { readForm, sum, type Form } from "../src/read.ts";
import { mainColor, recolor, scratch, STARTS, turn, type Orientation } from "../src/scratch.ts";

const root = join(import.meta.dirname, "..");
const from = async (id: string, orientation: Orientation = "portrait") => {
  const s = STARTS.find((x) => x.id === id)!;
  return scratch({ ...s, ...(s.builtin ? {} : { yaml: await readFile(join(root, `themes/${s.id}.yaml`), "utf8") }) }, orientation);
};
const run = async (form: Form, plan: Plan) => {
  const kit = build(form, plan), warnings: string[] = [];
  const xlsx = await convert(kit.sample, { theme: "theme.yaml", loadFile: async (path) => (path.endsWith(TEMPLATE) ? kit.template : new TextEncoder().encode(kit.theme)), onWarning: (w) => { if (!byStudio(String(w))) warnings.push(String(w)); } });
  return { kit, warnings, all: Object.entries(unzipSync(xlsx)).filter(([n]) => n.endsWith(".xml")).map(([, x]) => strFromU8(x)).join("") };
};
const example = async () => { const form = readForm(new Uint8Array(await readFile(join(root, "examples/form.xlsx")))); return { form, plan: guess(form, "画面設計書") }; };

for (const orientation of ["portrait", "landscape"] as const) test(`どの出発点からも、${orientation === "portrait" ? "縦" : "横"}のテーマを作れる`, async () => {
  for (const { id } of STARTS) {
    const { form, plan } = await from(id, orientation), { kit, warnings, all } = await run(form, plan);
    assert.deepEqual([kit.lost, warnings], [[], []], id);
    assert.ok(all.includes("備品貸出管理システム") && !all.includes("{{"), id);
  }
});

test("足した文字と押印欄が Excel に入る。重ねて置けないものは知らせる", async () => {
  const { form, plan } = await from("blank");
  const text: TextPart = { id: "a", sheet: 0, kind: "text", x: 40, y: 600, width: 200, height: 40, text: "社外秘の写し", font: { bold: true }, h: "left", v: "center", fill: null, border: {} };
  plan.parts.push(text, { id: "b", sheet: 0, kind: "stamps", x: 400, y: 600, width: 240, height: 100, names: ["部長", "課長"], dated: false, font: {}, fill: null, edge: { line: "thin", color: "000000" } });
  const { kit, all } = await run(form, plan);
  assert.deepEqual(kit.lost, []);
  for (const word of ["社外秘の写し", "部長", "課長"]) assert.ok(all.includes(word), word);
  plan.parts.push({ ...text, id: "c", x: 60, y: 620, text: "重なった文字" });
  assert.ok(build(form, plan).lost.length > 0);
});

test("取り込んだ文字を動かし、消し、戻せる", async () => {
  const { form, plan } = await example();
  const item = items(form, plan, 0).find((i) => i.text === "社外秘")!, part = lift(form, plan, item.id) as TextPart;
  const shape = form.sheets[0]!.shapes[item.shape!]!;
  assert.deepEqual([part.x, part.y, part.width, part.height, part.text], [shape.x, shape.y, shape.width, shape.height, "社外秘"]);
  plan.gone.push(item.id);
  assert.ok(!items(form, plan, 0).some((i) => i.id === item.id));
  assert.ok(!(await run(form, plan)).all.includes("社外秘"));
  plan.parts.push({ ...part, y: part.y + 400 });
  assert.ok((await run(form, plan)).all.includes("社外秘"));
  plan.gone = []; plan.parts = [];
  assert.ok(items(form, plan, 0).some((i) => i.id === item.id));
});

test("表紙は紙1ページ分の高さから始まり、印刷範囲を変えられる", async () => {
  const { form, plan } = await example(), rows = current(form, plan, 0)!.rowPx;
  assert.ok(sum(rows) > pagePx(form.sheets[0]!) * 0.9 && sum(rows) <= pagePx(form.sheets[0]!) * 1.01, `${sum(rows)} / ${pagePx(form.sheets[0]!)}`);
  plan.area[0] = { rows: 30, cols: 25 };
  assert.deepEqual(areaOf(form, plan, 0), { rows: 30, cols: 25 });
  const s = current(form, plan, 0)!;
  assert.deepEqual([s.rowPx.length, s.colPx.length], [30, 25]);
});

test("新しいパーツは、置いてあるものを避けて置く", async () => {
  const { form, plan } = await from("formal"), s = current(form, plan, 0)!;
  const taken = plan.parts.filter((p) => p.kind !== "text" || p.text).flatMap((p) => expand(p, s));
  const box = freeSpot({ width: 240, height: 100 }, taken, s);
  assert.ok(!taken.some((t) => overlap(t, box)));
});

test("基調の色を変えると、見出しと表紙の色がそろう", async () => {
  const { plan } = await from("corporate-blue"), before = mainColor(plan);
  recolor(plan, "17695B");
  assert.equal(mainColor(plan), "17695B");
  assert.ok(!JSON.stringify([plan.look, plan.parts, plan.base]).toUpperCase().includes(before));
});

for (const [name, a, b] of [["横", "portrait", "landscape"], ["縦", "landscape", "portrait"]] as const) test(`用紙の向きを${name}に変えても、パーツがはみ出したり消えたりしない`, async () => {
  for (const { id } of STARTS) {
    const { form, plan } = await from(id, a), next = turn(form, plan, b), s = current(next, plan, 0)!;
    for (const p of plan.parts.filter((x) => x.sheet === 0)) assert.ok(p.x >= 0 && p.y >= 0 && p.x + p.width <= sum(s.colPx) && p.y + p.height <= sum(s.rowPx), `${id} ${p.id}`);
    assert.deepEqual((await run(next, plan)).kit.lost, [], id);
  }
});
