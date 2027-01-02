// 右の欄の、表現を広げるところ。辺ごとの線、文字の飾りと向き、繰り返し、マス目ペイント。
import type { Edge } from "../masugrid/src/xlsx.ts";
import { countOf, packed, type TextPart } from "../src/parts.ts";
import { check, color, h, segRow, stepper } from "./dom.ts";
import { fold } from "./panels.ts";
import type { Ctx } from "./parts.ts";

/** マス目ペイントの筆。パーツを選び直しても、色は残す */
export const brush: { color: string; size: number; erase: boolean } = { color: "1F5FA8", size: 1, erase: false };

const toggles = (label: string, list: [string, string, boolean, (on: boolean) => void][]) => h("div", { className: "row" }, h("label", {}, label),
  h("span", { className: "seg marks", role: "group", "aria-label": label }, list.map(([cls, name, on, change]) => { const b = h("button", { type: "button", className: cls, title: name, "aria-label": name, "aria-pressed": String(on), onclick: () => { const v = b.getAttribute("aria-pressed") !== "true"; b.setAttribute("aria-pressed", String(v)); change(v); } }, h("i", {})); return b; })));

/** 太字、斜体、下線、取り消し線 */
export const marks = (p: TextPart, c: Ctx) => toggles("スタイル", ([["bold", "太字"], ["italic", "斜体"], ["underline", "下線"], ["strike", "取り消し線"]] as const).map(([k, name]) => [`mark-${k}`, name, Boolean(p.font[k]), (v) => { if (v) p.font[k] = true; else delete p.font[k]; c.change(); }]));
export const turn = (p: TextPart, c: Ctx) => segRow("方向", [["横書き", 0], ["縦書き", 255]] as const, p.rotation === 255 ? 255 : 0, (v) => { if (v) p.rotation = v; else delete p.rotation; c.change(); });
/** 枠の線を、辺ごとに付け外しする */
export const sidesRow = (p: TextPart, c: Ctx, edge: Edge) => toggles("線を引く辺", ([["left", "左"], ["top", "上"], ["right", "右"], ["bottom", "下"]] as const).map(([k, name]) => [`edge-${k}`, `${name}の線`, Boolean(p.border[k]), (v) => { const { [k]: _, ...rest } = p.border; p.border = v ? { ...rest, [k]: edge } : rest; c.change(true); }]));

const group = (title: string, ...kids: Parameters<typeof h>[2][]) => h("div", {}, h("h3", {}, title), ...kids);

export function repeatPanel(p: TextPart, c: Ctx): HTMLElement {
  const r = p.repeat;
  const n = r && countOf(p), box = fold("repeat", "繰り返し", n ? `${n.cols} × ${n.rows}` : "なし", check("繰り返す", Boolean(r), (v) => {
    if (v) { const gap = p.height <= c.step.y && p.width > p.height * 2 ? { dx: p.width, dy: c.step.y * 2 } : { dx: p.width + (p.fill ? p.width : c.step.x), dy: p.height }; const w = p.width, hh = p.height; p.repeat = { w, h: hh, ...gap }; if (gap.dy > hh) p.height = Math.min(c.height - p.y, hh + gap.dy * 4); else p.width = Math.min(c.width - p.x, w + gap.dx * 4); const fit = countOf(p); p.width = w + (fit.cols - 1) * gap.dx; p.height = hh + (fit.rows - 1) * gap.dy; } // 用紙に収まる数に、選択の枠も合わせる
    else if (r) { p.width = r.w; p.height = r.h; delete p.repeat; }
    c.change(true);
  }), r && (() => {
    const n = countOf(p), set = () => c.change(true);
    return [
      stepper("数（横）", n.cols, () => [1, Math.floor((c.width - p.x - r.w) / r.dx) + 1], (v) => { p.width = r.w + (v - 1) * r.dx; set(); }),
      n.cols > 1 && stepper("間隔（横）", Math.round(r.dx / c.step.x), () => [Math.max(1, Math.round(r.w / c.step.x)), Math.floor((c.width - p.x - r.w) / (n.cols - 1) / c.step.x)], (v) => { r.dx = v * c.step.x; p.width = r.w + (n.cols - 1) * r.dx; set(); }),
      stepper("数（縦）", n.rows, () => [1, Math.floor((c.height - p.y - r.h) / r.dy) + 1], (v) => { p.height = r.h + (v - 1) * r.dy; set(); }),
      n.rows > 1 && stepper("間隔（縦）", Math.round(r.dy / c.step.y), () => [Math.max(1, Math.round(r.h / c.step.y)), Math.floor((c.height - p.y - r.h) / (n.rows - 1) / c.step.y)], (v) => { r.dy = v * c.step.y; p.height = r.h + (n.rows - 1) * r.dy; set(); }),
      Boolean(p.text.trim()) && check("連番にする（1, 2, 3 / A, B, C）", Boolean(r.serial), (v) => { if (v) { r.serial = true; if (!/\d|[A-Z]/.test(p.text)) p.text = "1"; } else delete r.serial; set(); }),
    ];
  })());
  if (r) box.setAttribute("open", "");
  return box;
}

export function paintPanel(p: TextPart, c: Ctx, start: () => void, holding: boolean): HTMLElement[] {
  const used = [...new Set(p.paint!.map((d) => d.color))];
  return [group("マス目ペイント",
    h("div", { className: "row" }, h("button", { type: "button", className: `button${holding ? " is-on" : ""}`, onclick: start }, holding ? "塗り終える" : "続けて塗る")),
    segRow("ペン", [["塗る", false], ["消す", true]] as const, brush.erase, (v) => { brush.erase = v; }),
    segRow("太さ", [["1", 1], ["2", 2], ["3", 3]] as const, brush.size, (v) => { brush.size = v; }),
    color("ペンの色", brush.color, (v) => { brush.color = v; brush.erase = false; c.change(true); })),
  group("使っている色", ...used.slice(0, 8).map((u) => color(`${p.paint!.filter((d) => d.color === u).length} マス`, u, (v) => { p.paint = p.paint!.map((d) => (d.color === u ? { ...d, color: v } : d)); brush.color = v; c.change(true); })))];
}
/** シートの上のセルを塗る。at は、シートの左上から */
export function dab(p: TextPart, cells: { x: number; y: number; w: number; h: number }[]): void {
  const key = (d: { x: number; y: number }) => `${Math.round(d.x)},${Math.round(d.y)}`, all = new Map(p.paint!.map((d) => { const q = { ...d, x: d.x + p.x, y: d.y + p.y }; return [key(q), q]; }));
  for (const q of cells) if (brush.erase) all.delete(key(q)); else all.set(key(q), { ...q, color: brush.color });
  if (all.size) Object.assign(p, packed([...all.values()]));
}
