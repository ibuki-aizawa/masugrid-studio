// 直している途中の表紙とページ枠を描く。Excel を作り直すのを待たずに、今のパーツをそのまま見せる。
import { items, itemId, type Plan } from "../src/guess.ts";
import { exampleOf, labelOf, used } from "../src/keys.ts";
import { current, expand, frameOf, type Box, type Part } from "../src/parts.ts";
import { cellText, starts, sum, type Form, type FormSheet } from "../src/read.ts";
import { h } from "./dom.ts";
import { paper, shape } from "./draw.ts";

/** キャンバスで選べるもの。part は画面で置いたパーツ、ほかは様式にもとからあるもの */
export interface Spot { id: string; box: Box; name: string; keys: string[]; part: boolean; set: boolean; hollow: boolean; ratio?: number }
export interface Composed { el: HTMLElement; sheet: FormSheet; width: number; height: number; spots: Spot[]; redraw(p: Part): void }

const fill = (plan: Plan, sheet: string) => (text: string) => text.replace(/\{\{\s*([\w.-]+)\s*\}\}/g, (_, k: string) => (k === "sheet" ? sheet : k === "page" || k === "pages" ? "1" : plan.samples[k] || exampleOf(k)));

const urls = new WeakMap<Uint8Array, string>();
function url(data: Uint8Array, ext: string): string {
  let u = urls.get(data);
  if (!u) urls.set(data, u = URL.createObjectURL(new Blob([data as BlobPart], { type: `image/${ext}` })));
  return u;
}

export const partName = (p: Part): string => (p.kind === "image" ? p.alt || "画像" : p.kind === "stamps" ? `押印欄（${p.names.join("、")}）`
  : p.text.trim() ? [...new Set([p.label?.text, used(p.text).length ? used(p.text).map(labelOf).join("・") : p.text.replace(/\s+/g, " ")])].filter(Boolean).join(": ") : p.fill ? "塗った四角" : ["box", "own"].includes(frameOf(p.border)) ? "四角の枠" : "線");

export function compose(form: Form, plan: Plan, index: number): Composed {
  const s = current(form, plan, index)!, ready = fill(plan, s.name);
  const cells = new Map(s.cells);
  for (const [k, c] of cells) if (used(cellText(c.value)).length) cells.set(k, { ...c, value: ready(cellText(c.value)) }); // 様式にもとから書いてある変数
  for (const [id, text] of Object.entries(plan.texts)) {
    const [n, k] = id.split("/") as [string, string];
    if (Number(n) === index && k.includes(",") && !plan.gone.includes(id)) cells.set(k, { value: ready(text), style: s.cells.get(k)?.style ?? {} });
  }
  const shapes = s.shapes.map((x, i) => ({ ...x, id: itemId(index, i) })).filter((x) => !plan.gone.includes(x.id)).map((x) => ({ ...x, text: ready(plan.texts[x.id] ?? x.text) }));
  const el = paper({ ...s, cells, shapes });

  const nodes = new Map<string, HTMLElement[]>();
  const make = (p: Part): HTMLElement[] => (p.kind === "image"
    ? [Object.assign(h("img", { src: url(p.data, p.ext), alt: p.alt, className: "cell", draggable: false }), { style: `left:${p.x}px;top:${p.y}px;width:${p.width}px;height:${p.height}px` })]
    : expand(p, s).map((x) => shape({ ...x, text: ready(x.text) }, plan.look.font)));
  const empty = (p: Part) => p.kind === "text" && !p.text.trim() && !p.label;
  // 文字のない四角、文字、画像の順に重なる。エクスポートしたときと同じ
  const own = plan.parts.filter((p) => p.sheet === index);
  const order = [...own.filter(empty), ...own.filter((p) => !empty(p) && p.kind !== "image"), ...own.filter((p) => p.kind === "image")];
  for (const p of order) { const list = make(p); nodes.set(p.id, list); el.append(...list); }

  const xs = starts(s.colPx), ys = starts(s.rowPx);
  const spots: Spot[] = items(form, plan, index).flatMap((i): Spot[] => {
    const text = plan.texts[i.id], keys = used(text ?? i.text);
    const pic = i.picture === undefined ? undefined : form.sheets[index]!.pictures[i.picture]!;
    const x = i.shape === undefined ? undefined : s.shapes[i.shape]!, r = i.range;
    if (r && (r.row + r.rows >= ys.length || r.col + r.cols >= xs.length)) return [];
    const box = pic ? { x: xs[pic.col]! + pic.offsetX, y: ys[pic.row]! + (pic.offsetY ?? 0), width: pic.width, height: pic.height }
      : x ? { x: x.x, y: x.y, width: x.width, height: x.height } : { x: xs[r!.col]!, y: ys[r!.row]!, width: xs[r!.col + r!.cols]! - xs[r!.col]!, height: ys[r!.row + r!.rows]! - ys[r!.row]! };
    return [{ id: i.id, box, name: pic ? pic.alt || "画像" : i.text || "空のセル", keys, part: false, set: keys.length > 0 || text !== undefined, hollow: false, ...(pic && { ratio: pic.width / pic.height }) }];
  });
  for (const p of order) {
    const keys = p.kind === "text" ? used(p.text) : [];
    spots.push({ id: p.id, box: p, name: partName(p), keys, part: true, set: keys.length > 0, hollow: empty(p) && p.kind === "text" && !p.fill, ...(p.kind === "image" && { ratio: p.width / p.height }) });
  }
  return {
    el, sheet: s, width: sum(s.colPx), height: sum(s.rowPx), spots,
    redraw(p) {
      const old = nodes.get(p.id) ?? [], next = make(p);
      if (old[0]) old[0].before(...next); else el.append(...next);
      for (const n of old) n.remove();
      nodes.set(p.id, next);
    },
  };
}
