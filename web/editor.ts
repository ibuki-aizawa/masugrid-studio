// キャンバスの上で、パーツを選び、動かし、大きさを変える。マウス、指、キーボードのどれでも使える。
import { labelOf } from "../src/keys.ts";
import { clamp, snapper, type Box, type Part } from "../src/parts.ts";
import { gridStep } from "../src/read.ts";
import type { Composed, Spot } from "./compose.ts";
import { h } from "./dom.ts";

interface Actions {
  now: string | undefined; flagged: string[];
  /** パーツを動かせる高さ。ヘッダーフッターでは、枠の下まで */
  height: number;
  choose(id: string): void;
  /** キャンバスの上で、文字を直し始める */
  edit(id: string): void;
  /** 動かしている途中の見た目に使うパーツ。様式にもとからあるものは、写しを作って返す */
  part(id: string): Part | undefined;
  /** 動かしている途中の場所 */
  moving(box: Box): void;
  move(id: string, box: Box): void;
  /** 動かし終えたか、やめた */
  settled(): void;
}
type Dir = readonly [number, number];
const DIRS = { nw: [-1, -1], n: [0, -1], ne: [1, -1], w: [-1, 0], e: [1, 0], sw: [-1, 1], s: [0, 1], se: [1, 1] } as const satisfies Record<string, Dir>;

let live = false;
/** 動かしている途中か。途中でキャンバスを描き直さないために見る */
export const dragging = () => live;
/** 大きさを、セルの数で言う。セルの大きさがそろっていないシートでは px で言う */
export function sizeText(view: Composed, b: Box): string {
  const { x, y } = gridStep(view.sheet), n = (v: number) => String(Math.round(v * 10) / 10);
  return x >= 14 && y >= 14 ? `${n(b.width / x)} × ${n(b.height / y)} セル` : `${Math.round(b.width)} × ${Math.round(b.height)} px`;
}

/** パーツの上に、押せる所を重ねた板を作る */
export function overlay(view: Composed, act: Actions): HTMLElement {
  const layer = h("div", { className: "layer" });
  Object.assign(layer.style, { width: `${view.width}px`, height: `${view.height}px` });
  for (const spot of view.spots) layer.append(button(view, layer, spot, act));
  return layer;
}
/** 選んでいるパーツを、矢印キーで動かした先 */
export function nudged(view: Composed, spot: Spot, [dx, dy]: Dir, resize: boolean, by: number, height: number): Box {
  const s = gridStep(view.sheet);
  return moved(view, spot, dx * s.x * by, dy * s.y * by, resize ? DIRS.se : undefined, height, { x: (v) => v, y: (v) => v });
}
function moved(view: Composed, spot: Spot, dx: number, dy: number, dir: Dir | undefined, high: number, by: { x(v: number): number; y(v: number): number }): Box {
  const { x, y, width, height } = spot.box, step = gridStep(view.sheet);
  if (!dir) return clamp({ x: by.x(x + dx), y: by.y(y + dy), width, height }, view.width, high);
  const [r, b] = [x + width, y + height];
  if (spot.ratio) { // 画像は、縦横の比を保つ
    const grow = Math.abs(dx) > Math.abs(dy) ? dx * (dir[0] || 1) : dy * (dir[1] || 1) * spot.ratio;
    const w = Math.max(16, Math.min(dir[0] < 0 ? r : view.width - x, (dir[1] < 0 ? b : high - y) * spot.ratio, width + grow)), t = w / spot.ratio;
    return { x: dir[0] < 0 ? r - w : x, y: dir[1] < 0 ? b - t : y, width: w, height: t };
  }
  const left = dir[0] < 0 ? Math.max(0, Math.min(r - step.x, by.x(x + dx))) : x, right = dir[0] > 0 ? Math.min(view.width, Math.max(x + step.x, by.x(r + dx))) : r;
  const top = dir[1] < 0 ? Math.max(0, Math.min(b - step.y, by.y(y + dy))) : y, bottom = dir[1] > 0 ? Math.min(high, Math.max(y + step.y, by.y(b + dy))) : b;
  return { x: left, y: top, width: right - left, height: bottom - top };
}

function button(view: Composed, layer: HTMLElement, spot: Spot, act: Actions): HTMLElement {
  const now = spot.id === act.now, snap = snapper(view.sheet);
  const size = now && h("em", { className: "size", "aria-hidden": "true" }, sizeText(view, spot.box));
  const el = h("button", {
    type: "button", "data-id": spot.id, "aria-pressed": String(now),
    className: ["spot", spot.part && "is-part", spot.set && "is-set", spot.hollow && "is-hollow", now && "is-now", act.flagged.includes(spot.id) && "is-lost"].filter(Boolean).join(" "),
    "aria-label": `${spot.name}${spot.keys.length ? `。変数: ${spot.keys.map(labelOf).join("、")}` : ""}`,
  }, spot.hollow && ["left", "top", "right", "bottom"].map((side) => h("i", { className: `rim rim-${side}` })),
    spot.keys.length > 0 && h("b", {}, spot.keys.map(labelOf).join("・")), size,
    now && Object.keys(DIRS).filter((d) => !spot.ratio || d.length > 1).map((d) => h("i", { className: `grip grip-${d}`, "data-dir": d, "aria-hidden": "true" })));
  const show = (b: Box) => Object.assign(el.style, { left: `${b.x}px`, top: `${b.y}px`, width: `${b.width}px`, height: `${b.height}px` });
  show(spot.box);

  let suppress = false;
  el.addEventListener("click", (e) => {
    if (suppress) { suppress = false; return; }
    if (!now || !e.detail) return act.choose(spot.id);
    // 選んである枠の中をもう一度押したら、下にあるものを選ぶ
    const under = spot.hollow && document.elementsFromPoint(e.clientX, e.clientY).map((x) => x.closest<HTMLElement>(".spot")).find((x) => x && x !== el && layer.contains(x));
    if (under) act.choose(under.dataset.id!);
  });
  el.addEventListener("dblclick", () => act.edit(spot.id));
  el.addEventListener("pointerdown", (e) => {
    if (e.button || !e.isPrimary || (e.pointerType !== "mouse" && !now)) return; // 指では、選んでから動かす。選ぶ前はキャンバスを送れるようにする
    const dir = DIRS[(e.target as Element).closest<HTMLElement>(".grip")?.dataset.dir as keyof typeof DIRS] as Dir | undefined;
    const k = layer.getBoundingClientRect().width / view.width, from = { x: e.clientX, y: e.clientY };
    let box: Box | undefined, ghost: Part | undefined;
    suppress = false;
    const move = (m: PointerEvent) => {
      if (m.pointerId !== e.pointerId) return;
      const [dx, dy] = [m.clientX - from.x, m.clientY - from.y];
      if (!box && Math.hypot(dx, dy) < 4) return;
      if (!box) { live = true; ghost = act.part(spot.id); el.classList.add("is-live"); layer.classList.add("is-live"); }
      box = moved(view, spot, dx / k, dy / k, dir, act.height, snap);
      show(box);
      if (size) size.textContent = sizeText(view, box);
      act.moving(box);
      if (ghost) { ghost = { ...ghost, ...box }; view.redraw(ghost); }
    };
    const end = (m: PointerEvent) => {
      if (m.pointerId !== e.pointerId) return;
      removeEventListener("pointermove", move); removeEventListener("pointerup", end); removeEventListener("pointercancel", end);
      live = false;
      if (!box) return;
      suppress = true;
      setTimeout(() => { suppress = false; });
      if (m.type === "pointerup") act.move(spot.id, box); else act.settled();
    };
    addEventListener("pointermove", move); addEventListener("pointerup", end); addEventListener("pointercancel", end);
  });
  return el;
}
