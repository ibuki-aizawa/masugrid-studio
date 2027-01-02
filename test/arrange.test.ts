import assert from "node:assert/strict";
import { test } from "node:test";
import { align, cloned, mates, restack, shifted, spread, unitsIn } from "../src/arrange.ts";
import type { Part } from "../src/parts.ts";

const box = (id: string, x: number, y: number, width: number, height: number, group?: string): Part =>
  ({ kind: "text", id, sheet: 0, x, y, width, height, text: id, font: {}, h: "left", v: "center", fill: null, border: {}, ...(group && { group }) });
const grid = { x: (v: number) => Math.round(v / 20) * 20, y: (v: number) => Math.round(v / 20) * 20 }, page = { width: 700, height: 1000 };
const at = (list: Part[]) => list.map((p) => [p.x, p.y]);

test("整列は、選んだ範囲に合わせる。1つだけなら、ページに合わせる", () => {
  const two = () => [box("a", 40, 40, 100, 40), box("b", 200, 200, 60, 20)];
  for (const [how, want] of [["left", [[40, 40], [40, 200]]], ["right", [[160, 40], [200, 200]]], ["top", [[40, 40], [200, 40]]], ["bottom", [[40, 180], [200, 200]]]] as const) { const l = two(); align(l, how, page, grid); assert.deepEqual(at(l), want, how); }
  const one = [box("a", 40, 40, 100, 40)];
  align(one, "center", page, grid); align(one, "bottom", page, grid);
  assert.deepEqual(at(one), [[300, 960]]);
});
test("グループは、ひとまとまりでそろえる。中の並びは変わらない", () => {
  const l = [box("a", 40, 40, 40, 40, "g"), box("b", 100, 60, 40, 40, "g"), box("c", 300, 200, 40, 40)];
  assert.equal(unitsIn(l), 2); assert.deepEqual(mates(l, "a"), ["a", "b"]); assert.deepEqual(mates(l, "c"), ["c"]);
  align(l, "right", page, grid);
  assert.deepEqual(at(l), [[240, 40], [300, 60], [300, 200]]);
});
test("等間隔に並べる。両端は動かない。2つでは何もしない", () => {
  const l = [box("a", 0, 0, 40, 20), box("c", 400, 0, 40, 20), box("b", 60, 0, 40, 20)];
  spread(l, "x", grid); assert.deepEqual(at(l), [[0, 0], [400, 0], [200, 0]]);
  const two = l.slice(0, 2); spread(two, "x", grid); assert.deepEqual(at(two), [[0, 0], [400, 0]]);
});
test("まとめて動かしても、紙からはみ出さない", () => {
  assert.deepEqual(shifted([box("a", 20, 20, 40, 40), box("b", 600, 20, 80, 40)], 100, -100, 700, 1000), { dx: 20, dy: -20 });
});
test("複製したグループは、写しどうしのグループになる。1つだけの写しは、グループに入らない", () => {
  let n = 0; const l = [box("a", 0, 0, 20, 20, "g"), box("b", 20, 0, 20, 20, "g")], next = cloned(l, () => `n${n++}`);
  assert.equal(next[0]!.group, next[1]!.group); assert.notEqual(next[0]!.group, "g");
  assert.equal(cloned([l[0]!], () => "x")[0]!.group, undefined);
  assert.deepEqual(restack([...l, box("c", 0, 0, 1, 1)], ["a", "b"], "front").map((p) => p.id), ["c", "a", "b"]);
});
