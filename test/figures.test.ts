import assert from "node:assert/strict";
import { test } from "node:test";
import { SpecError, type DiagramSource } from "../masugrid/src/index.ts";
import { figures, fold, hasImages } from "../web/figures.ts";

const THEME = { theme: "neutral", variables: {} };
const at = (...codes: string[]): DiagramSource[] => codes.map((code, i) => ({ code, line: 10 + i }));
const pic = (text: string) => ({ data: new TextEncoder().encode(text), width: 1, height: 1 });
const show = (t: { diagrams: { data: Uint8Array }[] }) => t.diagrams.map((d) => new TextDecoder().decode(d.data));
const on = () => true;
/** 描いた図の中身を、順に覚える */
function setup() {
  const drew: string[] = [];
  const charts = figures(async (sources, theme) => sources.map(({ code, line }) => {
    drew.push(code);
    if (code === "bad") throw new SpecError(`${line} 行目の Mermaid を図にできません: Parse error`);
    if (code === "offline") throw new SpecError("図を描く部品を読み込めません");
    return { ...pic(`${code}:${theme.theme}`), title: "", alt: "" };
  }), async (text) => pic(`[${text}]`));
  return { drew, charts };
}

test("描いた図を使い回し、図かテーマが変わったものだけを描き直す", async () => {
  const { drew, charts } = setup();
  await charts.draw(at("a", "b", "a"), THEME, on);
  assert.deepEqual(drew, ["a", "b"]);
  assert.deepEqual(show(await charts.take(at("a", "b", "a"), THEME)), ["a:neutral", "b:neutral", "a:neutral"]);
  await charts.draw(at("b", "c", "a"), THEME, on);
  await charts.draw(at("b"), { ...THEME, theme: "forest" }, on);
  assert.deepEqual(drew, ["a", "b", "c", "b"]);
});

test("描いている間は前の図を見せ、描けていないことを伝える", async () => {
  const { charts } = setup();
  assert.deepEqual(await charts.take(at("a"), THEME).then((t) => [show(t), t.waiting]), [["[図を描いています…]"], true]);
  await charts.draw(at("a", "b"), THEME, on);
  await charts.take(at("a", "b"), THEME);
  const t = await charts.take(at("new", "a", "b2"), THEME); // 1つ足し、b を直した
  assert.deepEqual([show(t), t.waiting, t.broken], [["[図を描いています…]", "a:neutral", "[図を描いています…]"], true, []]);
  await charts.take(at("a", "b"), THEME);
  assert.deepEqual(show(await charts.take(at("a", "b2"), THEME)), ["a:neutral", "b:neutral"]);
  charts.forget();
  assert.deepEqual(show(await charts.take(at("a"), THEME)), ["[図を描いています…]"]);
});

test("図にできないものは、いまの行の番号と理由を出し、ほかの図は描く", async () => {
  const { drew, charts } = setup();
  await charts.draw(at("bad", "a"), THEME, on);
  const t = await charts.take(at("a", "bad"), THEME);
  assert.deepEqual([show(t)[0], t.waiting, t.broken], ["a:neutral", false, ["11 行目の Mermaid を図にできません: Parse error"]]);
  await charts.draw(at("bad"), THEME, on);
  assert.deepEqual(drew, ["bad", "a"]); // 直すまでは、描き直さない
});

test("部品を読み込めなかったときは、次に直したときにもう一度試す", async (t) => {
  t.mock.method(console, "error", () => {});
  const { drew, charts } = setup();
  await charts.draw(at("offline"), THEME, on);
  const got = await charts.take(at("offline"), THEME);
  assert.equal(got.waiting, false);
  assert.match(got.broken[0]!, /部品を読み込めません/);
  await charts.draw(at("offline"), THEME, on);
  assert.equal(drew.length, 2);
});

test("直し続けている間は、いらなくなった図を描かない", async () => {
  const { drew, charts } = setup();
  await Promise.all([charts.draw(at("a"), THEME, () => false), charts.draw(at("ab"), THEME, on)]);
  assert.deepEqual(drew, ["ab"]);
});

test("使っていない図は、決めた数だけ覚えておく", async () => {
  const { drew, charts } = setup(), many = Array.from({ length: 40 }, (_, i) => `n${i}`);
  await charts.draw(at(...many), THEME, on);
  await charts.take(at(...many), THEME);
  await charts.draw(at(...many), THEME, on);
  assert.equal(drew.length, 40); // 原稿にある図は、いくつあっても忘れない
  await charts.take(at("n39"), THEME);
  await charts.draw(at("n0", "n38"), THEME, on);
  assert.deepEqual(drew.slice(40), ["n0"]);
});

test("枠の文を折り返し、画像だけを見分ける", () => {
  assert.deepEqual(fold("3 行目の Mermaid を図にできません: あいう\nabcdefg", 6).slice(-3), ["あいう", "abcdef", "g"]);
  assert.deepEqual([hasImages("```mermaid\nA\n```"), hasImages("![絵](a.png)")], [false, true]);
});
