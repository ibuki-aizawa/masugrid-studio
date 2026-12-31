// 紙面の上で、部品を選び、動かし、大きさを変える。マウス、指、キーボードのどれでも使える。
import { labelOf } from "../src/keys.ts";
import { clamp, snapper, type Box, type Part } from "../src/parts.ts";
import { gridStep } from "../src/read.ts";
import type { Composed, Spot } from "./compose.ts";
import { h } from "./dom.ts";

interface Actions {
  now: string | undefined; flagged: string[];
  /** 部品を動かせる高さ。ページ枠では、枠の下まで */
  height: number;
  choose(id: string): void;
  /** 動かしている途中の見た目に使う部品。様式にもとからあるものは、写しを作って返す */
  part(id: string): Part | undefined;
  move(id: string, box: Box): void;
  remove(id: string): void;
  /** 動かし終えたか、やめた */
  settled(): void;
}

let live = false;
/** 動かしている途中か。途中で紙面を描き直さないために見る */
export const dragging = () => live;

export function overlay(view: Composed, act: Actions): void {
  for (const spot of view.spots) view.el.append(button(view, spot, act));
}

function button(view: Composed, spot: Spot, act: Actions): HTMLElement {
  const now = spot.id === act.now, { sheet } = view, snap = snapper(sheet), step = gridStep(sheet);
  const el = h("button", {
    type: "button", "data-id": spot.id, "aria-pressed": String(now),
    className: ["spot", spot.part && "is-part", spot.set && "is-set", spot.hollow && "is-hollow", now && "is-now", act.flagged.includes(spot.id) && "is-lost"].filter(Boolean).join(" "),
    "aria-label": `${spot.name}${spot.keys.length ? `。差し込み: ${spot.keys.map(labelOf).join("、")}` : ""}`,
  }, spot.hollow && ["left", "top", "right", "bottom"].map((side) => h("i", { className: `rim rim-${side}` })),
    spot.keys.length > 0 && h("b", {}, spot.keys.map(labelOf).join("・")), now && h("i", { className: "grip", "aria-hidden": "true" }));
  const show = (b: Box) => Object.assign(el.style, { left: `${b.x}px`, top: `${b.y}px`, width: `${b.width}px`, height: `${b.height}px` });
  show(spot.box);

  const moved = (dx: number, dy: number, resize: boolean, by: (v: number, axis: "x" | "y") => number): Box => {
    const { x, y, width, height } = spot.box;
    if (!resize) return clamp({ x: by(x + dx, "x"), y: by(y + dy, "y"), width, height }, view.width, act.height);
    let w = Math.max(step.x, Math.min(view.width, by(x + width + dx, "x")) - x), t = Math.max(step.y, Math.min(act.height, by(y + height + dy, "y")) - y);
    if (spot.ratio) { w = Math.max(16, Math.min(view.width - x, (act.height - y) * spot.ratio, width + (Math.abs(dx) > Math.abs(dy) ? dx : dy * spot.ratio))); t = w / spot.ratio; }
    return { x, y, width: w, height: t };
  };
  let suppress = false;
  el.addEventListener("click", () => { if (suppress) suppress = false; else act.choose(spot.id); });
  el.addEventListener("pointerdown", (e) => {
    if (e.button || !e.isPrimary || (e.pointerType !== "mouse" && !now)) return; // 指では、選んでから動かす。選ぶ前は紙面を送れるようにする
    const resize = (e.target as Element).closest(".grip") !== null;
    const k = view.el.getBoundingClientRect().width / view.width, from = { x: e.clientX, y: e.clientY };
    let box: Box | undefined, ghost: Part | undefined;
    suppress = false;
    const move = (m: PointerEvent) => {
      if (m.pointerId !== e.pointerId) return;
      const [dx, dy] = [m.clientX - from.x, m.clientY - from.y];
      if (!box && Math.hypot(dx, dy) < 4) return;
      if (!box) { live = true; ghost = act.part(spot.id); el.classList.add("is-live"); }
      box = moved(dx / k, dy / k, resize, (v, axis) => snap[axis](v));
      show(box);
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
  el.addEventListener("keydown", (e) => {
    const d = ({ ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] } as Record<string, [number, number]>)[e.key];
    if (d) { e.preventDefault(); act.move(spot.id, moved(d[0] * step.x, d[1] * step.y, e.shiftKey, (v) => v)); }
    else if (e.key === "Delete" || e.key === "Backspace") { e.preventDefault(); act.remove(spot.id); }
  });
  return el;
}
