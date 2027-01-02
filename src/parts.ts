// 表紙と枠に置くパーツ。位置と大きさは、シートの左上からの px で持ち、エクスポートするときにセルへ置き直す。
import type { Border, Edge, Font, Line, Picture, Style } from "../masugrid/src/xlsx.ts";
import type { Plan } from "./guess.ts";
import { at, cellText, common, edges, gridStep, MARGINS, PAPERS, starts, sum, type Form, type FormSheet, type Range, type Shape } from "./read.ts";

export interface Box { x: number; y: number; width: number; height: number }
interface Base extends Box {
  id: string; sheet: number;
  /** インポートした様式のセルや図形を動かしたものなら、元の itemId */
  from?: string;
  /** 同じ値のパーツは、ひとまとまりで選んで動かす */
  group?: string;
  /** 一覧に出す名前。付けていなければ、中身から決まる */
  name?: string;
}
/** 文字、変数、文字のない四角や線 */
export interface TextPart extends Base {
  kind: "text"; text: string;
  /** 左に付ける見出しのセル */
  label?: { text: string; width: number; font: Font; fill: string | null };
  font: Font; h: NonNullable<Style["h"]>; v: NonNullable<Style["v"]>; rotation?: number;
  fill: string | null; border: Border;
  indent?: number;
  /** 同じものを並べる。w と h は1つの大きさ、dx と dy は間隔。数は、パーツの大きさから決まる */
  repeat?: Repeat;
  /** マス目ペイント。位置は、パーツの左上から */
  paint?: Dab[];
  /** ページ全体の塗り */
  back?: boolean;
}
export interface Repeat { w: number; h: number; dx: number; dy: number; serial?: boolean; outer?: { left?: Edge | null; top?: Edge | null; right?: Edge | null; bottom?: Edge | null } }
export interface Dab { x: number; y: number; w: number; h: number; color: string }
/** 塗ったセルを、パーツの場所と中身にする */
export function packed(dabs: Dab[]): Box & { paint: Dab[] } {
  const x = Math.min(...dabs.map((d) => d.x)), y = Math.min(...dabs.map((d) => d.y));
  return { x, y, width: Math.max(...dabs.map((d) => d.x + d.w)) - x, height: Math.max(...dabs.map((d) => d.y + d.h)) - y, paint: dabs.map((d) => ({ ...d, x: d.x - x, y: d.y - y })) };
}
export const countOf = (p: TextPart): { cols: number; rows: number } => { const r = p.repeat; return r ? { cols: Math.max(1, Math.floor((p.width - r.w) / r.dx + 1.01)), rows: Math.max(1, Math.floor((p.height - r.h) / r.dy + 1.01)) } : { cols: 1, rows: 1 }; };
const serialText = (t: string, i: number) => t.replace(/\d+|[A-Z]/, (v) => (/\d/.test(v) ? String(Number(v) + i).padStart(v.length, "0") : String.fromCharCode(65 + ((v.charCodeAt(0) - 65 + i) % 26))));
/** 繰り返しの1つずつ */
export function copies(p: TextPart): TextPart[] {
  const r = p.repeat;
  if (!r) return [p];
  const { cols, rows } = countOf(p), { repeat: _, ...one } = p, o = r.outer;
  return Array.from({ length: cols * rows }, (_, i) => {
    const c = i % cols, y = Math.floor(i / cols), border = { ...p.border };
    const set = (d: "left" | "top" | "right" | "bottom", on: boolean) => { if (on && o && o[d] !== undefined) { if (o[d]) border[d] = o[d]!; else delete border[d]; } };
    set("left", c === 0); set("right", c === cols - 1); set("top", y === 0); set("bottom", y === rows - 1);
    return { ...one, x: p.x + c * r.dx, y: p.y + y * r.dy, width: r.w, height: r.h, border, text: r.serial ? serialText(p.text, i) : p.text };
  });
}
/** 押印欄 */
export interface StampPart extends Base { kind: "stamps"; names: string[]; dated: boolean; font: Font; fill: string | null; edge: Edge }
export interface ImagePart extends Base { kind: "image"; data: Uint8Array; ext: Picture["ext"]; alt: string }
export type Part = TextPart | StampPart | ImagePart;

let serial = 0;
export const partId = () => `p${++serial}`;
/** 前に作ったパーツを読み込んだとき、これから付ける id と重ならないようにする */
export const skipIds = (parts: Part[]): void => { serial = Math.max(serial, ...parts.map((p) => Number(/^p(\d+)$/.exec(p.id)?.[1] ?? 0))); };

// ---- 枠の形

export const FRAMES = [["none", "なし"], ["box", "四角で囲む"], ["bottom", "下の線"], ["rows", "上と下の線"], ["left", "左の線"]] as const;
export type Frame = (typeof FRAMES)[number][0] | "own";
export function frameOf(b: Border): Frame {
  const has = [b.left, b.top, b.right, b.bottom].map((e) => (e ? 1 : 0)).join("");
  const same = new Set([b.left, b.top, b.right, b.bottom].filter((e) => e !== undefined).map((e) => `${e.line}${e.color}`)).size < 2;
  return (same && ({ "0000": "none", "1111": "box", "0001": "bottom", "0101": "rows", "1000": "left" } as Record<string, Frame>)[has]) || "own";
}
export function framed(frame: Frame, e: Edge): Border {
  return { box: { left: e, top: e, right: e, bottom: e }, bottom: { bottom: e }, rows: { top: e, bottom: e }, left: { left: e } }[frame as string] ?? {};
}
export const edgeOf = (b: Border): Edge | undefined => b.bottom ?? b.top ?? b.left ?? b.right;

// ---- パーツを四角に分ける

const plainShape = (box: Box, over: Partial<Shape>): Shape => ({ ...box, text: "", font: {}, h: "left", v: "center", plain: true, ...over });

export function expand(p: Part, s: FormSheet): Shape[] {
  if (p.kind === "image") return [];
  if (p.kind === "text" && p.repeat) return copies(p).flatMap((one) => expand(one, s).map((x) => ({ ...x, soft: !x.text })));
  if (p.kind === "text" && p.paint) {
    const rows: Dab[] = [];
    for (const d of [...p.paint].sort((a, b) => a.y - b.y || a.x - b.x)) { const o = rows.at(-1); if (o && o.y === d.y && o.h === d.h && o.color === d.color && o.x + o.w === d.x) o.w += d.w; else rows.push({ ...d }); }
    const blocks: Dab[] = []; // 同じ幅で縦に続くものは、1つにする
    for (const d of rows) { const o = blocks.find((b) => b.x === d.x && b.w === d.w && b.color === d.color && b.y + b.h === d.y); if (o) o.h += d.h; else blocks.push(d); }
    return blocks.map((d) => plainShape({ x: p.x + d.x, y: p.y + d.y, width: d.w, height: d.h }, { fill: d.color }));
  }
  if (p.kind === "text" && p.back) return [plainShape({ x: 0, y: 0, width: sum(s.colPx), height: sum(s.rowPx) }, { fill: p.fill ?? undefined })];
  if (p.kind === "text") {
    const { text, font, h, v, rotation, border, label } = p, fill = p.fill ?? undefined;
    const w = label ? Math.min(label.width, p.width - 1) : 0;
    const value = plainShape({ x: p.x + w, y: p.y, width: p.width - w, height: p.height }, { text, font, h, v, rotation, fill, border, indent: p.indent });
    return label ? [plainShape({ x: p.x, y: p.y, width: w, height: p.height }, { text: label.text, font: label.font, h: label.fill ? "center" : "left", fill: label.fill ?? fill, border }), value] : [value];
  }
  const step = gridStep(s), row = Math.max(step.y, 18), border = framed("box", p.edge);
  const xs = p.names.map((_, i) => Math.round((p.width * i) / p.names.length / step.x) * step.x).concat(p.width);
  return p.names.flatMap((text, i) => {
    const x = p.x + xs[i]!, width = xs[i + 1]! - xs[i]!;
    return [
      plainShape({ x, y: p.y, width, height: row }, { text, font: p.font, h: "center", fill: p.fill ?? undefined, border }),
      plainShape({ x, y: p.y + row, width, height: p.height - row * (p.dated ? 2 : 1) }, { border }),
      ...(p.dated ? [plainShape({ x, y: p.y + p.height - row, width, height: row }, { text: width < 116 ? "年　月　日" : "　　年　　月　　日", font: { size: 9 }, h: "center", border })] : []),
    ];
  });
}

/** 文字のセルを先に置き、文字のない四角は、あとから置いたものが上になるように逆の順で敷く */
export const layered = <T extends { x: Shape }>(list: T[]): T[] => [...list.filter(({ x }) => x.text), ...list.filter(({ x }) => !x.text).reverse()];

// ---- 今の様子のシート

/** 用紙と余白、列の幅。印刷のときの大きさは、これで決まる */
export type Laid = Pick<FormSheet, "paper" | "orientation" | "margins" | "colPx">;
/** 用紙の幅と高さ(インチ)、余白、紙の上の1インチがキャンバスで何 px になるか。セルは、横幅を1ページに合わせた倍率で刷る */
function printOf(s: Laid, colPx = s.colPx) {
  const [short, long] = PAPERS[s.paper] ?? PAPERS[9]!, [pw, ph] = s.orientation === "landscape" ? [long, short] : [short, long], m = s.margins ?? MARGINS;
  return { pw, ph, m, inch: 96 / Math.min(1, ((pw - m.left - m.right) * 96) / sum(colPx)) };
}
/** 1ページに入る高さ(px) */
export function pagePx(s: Laid, colPx = s.colPx): number {
  const { ph, m, inch } = printOf(s, colPx);
  return (ph - m.top - m.bottom) * inch * 0.95;
}
/** 余白まで入れた用紙と、ヘッダーとフッターの文字が出る帯。どれも、印刷する範囲の左上からの位置 */
export function leafOf(s: Laid, size: { width: number; height: number }): { leaf: Box; header: Box; footer: Box } {
  const { pw, ph, m, inch } = printOf(s), width = Math.max(pw * inch, size.width), up = m.top * inch, height = Math.max(size.height + (m.top + m.bottom) * inch, ph * inch);
  const leaf = { x: (size.width - width - (m.left - m.right) * inch) / 2, y: -up, width, height }, BAR = 24;
  // Excel と同じで、用紙の端から 0.3 インチ内側に置く。余白が狭ければ、セルに重ならないように端へ寄せる
  const bar = (room: number) => Math.max(0, Math.min(0.3 * inch, room - BAR)), end = height - up;
  return { leaf, header: { x: 0, y: bar(up) - up, width: size.width, height: BAR }, footer: { x: 0, y: end - bar(end - size.height) - BAR, width: size.width, height: BAR } };
}

/** 表紙の印刷範囲の、初めの大きさ。1ページの下まで使えるように、足りない行を足す */
export function areaOf(form: Form, plan: Pick<Plan, "area">, sheet: number): { rows: number; cols: number } {
  if (plan.area[sheet]) return plan.area[sheet];
  const s = form.sheets[sheet]!, step = common(s.rowPx) ?? 20;
  return { cols: s.colPx.length, rows: s.rowPx.length + Math.max(0, Math.floor((pagePx(s) - sum(s.rowPx)) / step)) };
}

/** 動かしたり消したりしたものを除き、印刷範囲に合わせたシート。パーツは含まない */
export function current(form: Form, plan: Pick<Plan, "cover" | "gone" | "area">, sheet: number): FormSheet | undefined {
  const s = form.sheets[sheet];
  if (!s) return undefined;
  const gone = plan.gone.filter((id) => id.startsWith(`${sheet}/`)).map((id) => id.slice(id.indexOf("/") + 1));
  const cells = new Map(s.cells), merges = new Map(s.merges.map((m) => [`${m.row},${m.col}`, m]));
  for (const k of gone) {
    if (!k.includes(",")) continue;
    const [row, col] = at(k), m = merges.get(k) ?? { row, col, rows: 1, cols: 1 };
    for (let y = 0; y < m.rows; y++) for (let x = 0; x < m.cols; x++) cells.delete(`${row + y},${col + x}`);
    merges.delete(k);
  }
  const area = sheet === plan.cover ? areaOf(form, plan, sheet) : { rows: s.rowPx.length, cols: s.colPx.length };
  const fit = (px: number[], n: number) => (n <= px.length ? px.slice(0, n) : [...px, ...Array.from({ length: n - px.length }, () => common(px) ?? 20)]);
  const inside = (r: Range) => r.row + r.rows <= area.rows && r.col + r.cols <= area.cols;
  return {
    ...s, colPx: fit(s.colPx, area.cols), rowPx: fit(s.rowPx, area.rows),
    cells: new Map([...cells].filter(([k]) => { const [row, col] = at(k); return row < area.rows && col < area.cols; })),
    merges: [...merges.values()].filter(inside),
    pictures: s.pictures.map((p, i) => ({ p, i })).filter(({ p, i }) => !gone.includes(`pic${i}`) && p.row < area.rows && p.col < area.cols).map(({ p }) => p),
  };
}

// ---- インポートしたものを、パーツにする

/** 文字を1行で書くのに要る幅(px) */
export const widthOf = (text: string, size: number) => Math.max(0, ...text.split("\n").map((l) => [...l].reduce((n, ch) => n + (/[ -~｡-ﾟ]/.test(ch) ? 0.55 : 1), 0))) * size * 1.34 + 6;

/** 様式のセル、テキストボックス、画像を、同じ見た目のパーツにする */
export function lift(form: Form, plan: Plan, itemId: string): Part | undefined {
  const [n, k] = itemId.split("/") as [string, string], sheet = Number(n), s = form.sheets[sheet];
  if (!s) return undefined;
  const base = { id: partId(), sheet, from: itemId };
  const xs = starts(s.colPx), ys = starts(s.rowPx);
  if (k.startsWith("pic")) {
    const p = s.pictures[Number(k.slice(3))]!;
    return { ...base, kind: "image", x: xs[p.col]! + p.offsetX, y: ys[p.row]! + (p.offsetY ?? 0), width: p.width, height: p.height, data: p.data, ext: p.ext, alt: p.alt };
  }
  if (k.startsWith("box")) {
    const x = s.shapes[Number(k.slice(3))]!;
    const e: Edge | undefined = x.line && { line: x.line.width >= 2.2 ? "thick" : x.line.width >= 1.2 ? "medium" : "thin", color: x.line.color };
    return { ...base, kind: "text", x: x.x, y: x.y, width: x.width, height: x.height, text: plan.texts[itemId] ?? x.text, font: { ...x.font }, h: x.h === "general" ? "left" : x.h, v: x.v, fill: x.fill ?? null, border: x.border ?? (e ? framed("box", e) : {}) };
  }
  const [row, col] = at(k), m = s.merges.find((r) => r.row === row && r.col === col) ?? { row, col, rows: 1, cols: 1 };
  const style = s.cells.get(k)?.style ?? {}, text = plan.texts[itemId] ?? cellText(s.cells.get(k)?.value), border = edges(s, m);
  let width = xs[col + m.cols]! - xs[col]!;
  // 結合していないセルの文字は、右の空いたセルへはみ出して見えている。その分まで広げる
  if (m.cols === 1 && !style.wrap && text && !border.right) {
    const need = widthOf(text, style.font?.size ?? 11);
    for (let c = col + 1; c < s.colPx.length && width < need && !cellText(s.cells.get(`${row},${c}`)?.value); c++) width += s.colPx[c]!;
  }
  const kept = Object.fromEntries(Object.entries(border).filter(([, e]) => e)) as Border;
  return { ...base, kind: "text", x: xs[col]!, y: ys[row]!, width, height: ys[row + m.rows]! - ys[row]!, text, font: { ...style.font }, h: !style.h || style.h === "general" ? "left" : style.h, v: style.v ?? "bottom", rotation: style.rotation, fill: style.fill ?? null, border: kept };
}

// ---- 置く場所

/** 位置を、近いセルの境目にそろえる。セルの大きさがそろっていないシートでは、境目が遠ければ 10px 刻みにする */
export function snapper(s: FormSheet): { x: (v: number) => number; y: (v: number) => number } {
  const make = (px: number[]) => {
    const lines = starts(px), even = new Set(px).size === 1, end = lines.at(-1)!;
    return (v: number) => {
      const near = lines.reduce((a, b) => (Math.abs(b - v) < Math.abs(a - v) ? b : a));
      return even || Math.abs(near - v) < 7 ? near : Math.min(end, Math.max(0, Math.round(v / 10) * 10));
    };
  };
  return { x: make(s.colPx), y: make(s.rowPx) };
}

/** 紙の中に収める */
export function clamp(b: Box, width: number, height: number): Box {
  const w = Math.min(b.width, width), h = Math.min(b.height, height);
  return { x: Math.max(0, Math.min(b.x, width - w)), y: Math.max(0, Math.min(b.y, height - h)), width: w, height: h };
}

export const overlap = (a: Box, b: Box) => a.x < b.x + b.width - 1 && b.x < a.x + a.width - 1 && a.y < b.y + b.height - 1 && b.y < a.y + a.height - 1;

/** ほかと重ならない置き場所を、紙の中ほどから探す */
export function freeSpot(size: { width: number; height: number }, taken: Box[], s: FormSheet, height = sum(s.rowPx)): Box {
  const width = sum(s.colPx), { x: gx, y: gy } = gridStep(s);
  const lefts = taken.map((t) => t.x).filter((v) => v >= gx * 2), x = Math.min(lefts.length ? Math.min(...lefts) : gx * 2, Math.max(0, width - size.width)); // 置いてある文字の左端にそろえる
  const rows = Array.from({ length: Math.max(1, Math.floor((height - size.height) / gy) + 1) }, (_, i) => i * gy);
  const from = height * 0.45;
  for (const gap of [1, 0]) for (const y of [...rows.filter((v) => v >= from), ...rows.filter((v) => v < from).reverse()]) {
    for (let at = x; at + size.width <= width; at += gx * 2) {
      const box = { x: at, y, ...size }, room = { x: at - gap * gx, y: y - gap * gy, width: size.width + gap * gx * 2, height: size.height + gap * gy * 2 };
      if (!taken.some((t) => overlap(room, t))) return box;
    }
  }
  return { x, y: rows[Math.floor(rows.length / 2)]!, ...size };
}

export const LINE_NAMES: [Line, string][] = [["hair", "極細"], ["thin", "細い"], ["medium", "中くらい"], ["thick", "太い"], ["double", "二重"], ["dotted", "点線"]];
