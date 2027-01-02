// 複数のパーツを、まとめて動かす、そろえる、グループにする。
import type { Box, Part } from "./parts.ts";

export type Align = "left" | "center" | "right" | "top" | "middle" | "bottom";
export type Axis = "x" | "y";
type Snap = { x(v: number): number; y(v: number): number };

export function union(list: readonly Box[]): Box {
  const x = Math.min(...list.map((b) => b.x)), y = Math.min(...list.map((b) => b.y));
  return { x, y, width: Math.max(...list.map((b) => b.x + b.width)) - x, height: Math.max(...list.map((b) => b.y + b.height)) - y };
}
/** 同じグループのパーツの id。グループでなければ、それ自身 */
export function mates(parts: readonly Part[], id: string): string[] {
  const p = parts.find((p) => p.id === id);
  return p?.group ? parts.filter((q) => q.group === p.group && q.sheet === p.sheet).map((q) => q.id) : [id];
}
/** 並びを崩さずに動かす。全体が紙からはみ出すときは、はみ出さない所まで */
export function shifted(list: readonly Box[], dx: number, dy: number, width: number, height: number): { dx: number; dy: number } {
  const u = union(list);
  return { dx: Math.max(-u.x, Math.min(dx, width - u.x - u.width)), dy: Math.max(-u.y, Math.min(dy, height - u.y - u.height)) };
}
/** グループは、ひとまとまりで動かす */
function units<T extends Part>(list: readonly T[]): T[][] {
  const out = new Map<string, T[]>();
  for (const p of list) { const k = p.group ?? p.id; out.set(k, [...out.get(k) ?? [], p]); }
  return [...out.values()];
}
export const unitsIn = (list: readonly Part[]): number => units(list).length;
function move(unit: readonly Part[], dx: number, dy: number): void { for (const p of unit) { p.x += dx; p.y += dy; } }

/** そろえる。2つ以上なら選んだ範囲に、1つ（または1つのグループ）なら紙に合わせる */
export function align(list: readonly Part[], how: Align, page: { width: number; height: number }, snap: Snap): void {
  const all = units(list), to = all.length > 1 ? union(list) : { x: 0, y: 0, ...page };
  for (const u of all) {
    const b = union(u);
    if (how === "left") move(u, to.x - b.x, 0);
    if (how === "right") move(u, to.x + to.width - b.width - b.x, 0);
    if (how === "center") move(u, snap.x(to.x + (to.width - b.width) / 2) - b.x, 0);
    if (how === "top") move(u, 0, to.y - b.y);
    if (how === "bottom") move(u, 0, to.y + to.height - b.height - b.y);
    if (how === "middle") move(u, 0, snap.y(to.y + (to.height - b.height) / 2) - b.y);
  }
}
/** 両端はそのままで、間隔をそろえる。マス目に合わせるので、割り切れない分は1マスずつずれる */
export function spread(list: readonly Part[], axis: Axis, snap: Snap): void {
  const size = axis === "x" ? "width" : "height", all = units(list).map((u) => ({ u, b: union(u) })).sort((a, b) => a.b[axis] - b.b[axis]);
  if (all.length < 3) return;
  const from = all[0]!.b[axis], end = all.at(-1)!, gap = (end.b[axis] + end.b[size] - from - all.reduce((n, { b }) => n + b[size], 0)) / (all.length - 1);
  let at = from;
  for (const { u, b } of all) {
    const d = (b === end.b ? b[axis] : snap[axis](at)) - b[axis];
    move(u, axis === "x" ? d : 0, axis === "y" ? d : 0);
    at += b[size] + gap;
  }
}
/** 複製。グループは、写しどうしで新しいグループにする */
export function cloned(list: readonly Part[], id: () => string): Part[] {
  const groups = new Map<string, string>(), lone = (g: string) => list.filter((p) => p.group === g).length < 2;
  return list.map((p) => {
    const { from: _, ...rest } = structuredClone(p);
    if (rest.group && lone(rest.group)) delete rest.group; // グループの中の1つだけなら、写しは独り立ちする
    else if (rest.group) { if (!groups.has(rest.group)) groups.set(rest.group, id()); rest.group = groups.get(rest.group)!; }
    return { ...rest, id: id() } as Part;
  });
}
/** 重なりの順を変える。選んだものどうしの順は、そのまま */
export function restack(parts: readonly Part[], ids: readonly string[], to: "front" | "back"): Part[] {
  const mine = parts.filter((p) => ids.includes(p.id)), rest = parts.filter((p) => !ids.includes(p.id));
  return to === "front" ? [...rest, ...mine] : [...mine, ...rest];
}
