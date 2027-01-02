// はじめから作るときの、出発点。既存のテーマか白紙から、様式と同じ形(Form)と決めごと(Plan)を組み立てる。
import { parse } from "yaml";
import { coerce, resolveTheme, type Theme } from "../masugrid/src/theme.ts";
import type { Border, Font } from "../masugrid/src/xlsx.ts";
import type { Plan } from "./guess.ts";
import { clamp, framed, overlap, pagePx, partId, type Part, type StampPart, type TextPart } from "./parts.ts";
import { MARGINS, type Form, type FormSheet } from "./read.ts";
import type { HeadingLook, Look } from "./style.ts";

export type Json = Record<string, unknown>;
/** 選べる出発点。yaml は themes/ のファイルの中身。なければ Masugrid の組み込みのテーマ */
/** template は、ギャラリーのテーマに付いている雛形。表紙と枠が入っている */
export interface Start { id: string; name: string; note: string; yaml?: string; template?: Uint8Array; builtin?: "standard" | "mono" }
export const STARTS: Start[] = [
  { id: "corporate-blue", name: "Corporate Blue", note: "紺の帯の表紙" },
  { id: "modern", name: "Modern", note: "藍と青緑の2色" },
  { id: "minimal", name: "Minimal", note: "白と黒と余白" },
  { id: "formal", name: "Formal", note: "二重線の枠と押印欄" },
  { id: "standard", name: "標準", note: "Masugrid の初めの形", builtin: "standard" },
  { id: "blank", name: "白紙", note: "題名だけ", builtin: "mono" },
];

const CELL = 20;
export type Orientation = "portrait" | "landscape";

export async function scratch(start: Start, orientation: Orientation = "portrait"): Promise<{ form: Form; plan: Plan }> {
  const own = (start.yaml === undefined ? {} : coerce(parse(start.yaml, { schema: "failsafe" }))) as Json;
  const { name: _, extends: parent, excelTemplate: __, cover: ___, ...rest } = own;
  const base: Json = { extends: parent ?? start.builtin ?? "standard", ...rest };
  const theme = await resolveTheme(start.yaml === undefined ? start.builtin : own, async () => { throw new Error("ほかのファイルを使うテーマは選べません"); });
  const form = blankForm(orientation, theme.page.gridlines);
  const plan: Plan = {
    name: start.id === "blank" ? "新しいテーマ" : `${start.name} をもとにしたテーマ`,
    cover: 0, body: -1, frame: 0, left: 1, right: 1, texts: {}, samples: {}, look: lookOf(theme), parts: [], gone: [], area: {},
    base: { ...base, cover: { ...theme.cover }, page: { ...(base.page as Json | undefined), orientation, columns: null } }, bars: { header: { ...theme.header }, footer: { ...theme.footer } },
  };
  const { colPx, rowPx } = form.sheets[0]!;
  plan.parts = start.id === "blank" ? [title(theme, 2, Math.floor(rowPx.length * 0.3), colPx.length - 4, "center")] : coverParts(theme, colPx.length, rowPx.length);
  if (start.id === "blank") for (const h of plan.look.headings) Object.assign(h, { fill: null, line: null });
  return { form, plan };
}

/** 何も書かれていない、20px の方眼。1枚目が表紙、2枚目がヘッダーフッターの枠になる */
export function blankForm(orientation: Orientation, gridlines: boolean): Form {
  const sheet = (name: string): FormSheet => {
    const colPx = Array.from({ length: orientation === "landscape" ? 60 : 40 }, () => CELL);
    const s: FormSheet = {
      name, cells: new Map(), merges: [], pictures: [], colPx, rowPx: [], orientation, paper: 9, margins: { ...MARGINS }, gridlines,
      shapes: [], formulas: new Map(), titleRows: 0, hidden: false, lost: { charts: 0, images: 0, validations: false, conditional: false, comments: false },
    };
    s.rowPx = Array.from({ length: Math.floor(pagePx(s) / CELL) }, () => CELL);
    return s;
  };
  return { sheets: [sheet("表紙"), sheet("様式")] };
}

export function lookOf(t: Theme): Look {
  const heading = ({ size, bold, color, fill, line, lineColor, rows, barColor, indent }: Theme["headings"]["h1"]): HeadingLook => ({ size, bold, color, fill, line, lineColor, rows, barColor, indent });
  const { headFill, headColor, headBold, headAlign, line, lineColor, sides } = t.table;
  return {
    font: t.text.font, size: t.text.size, color: t.text.color,
    headings: [heading(t.headings.h1), heading(t.headings.h2), heading(t.headings.h3)],
    found: { h1: true, h2: true, h3: true, table: true, history: true },
    titles: { size: t.titles.size ?? t.headings.h1.size, color: t.titles.color ?? t.headings.h1.color, align: t.titles.align },
    table: { headFill, headColor, headBold, headAlign, line, lineColor, sides },
    history: { use: t.sheets.revisions, label: t.labels.revisions, columns: null, rows: 0 },
    toc: { use: t.sheets.toc, label: t.labels.toc },
  };
}

// ---- 表紙のパーツ。Masugrid の雛形なしの表紙(cover.ts)と、同じ組み方にする

const px = (row: number, col: number, rows: number, cols: number) => ({ x: col * CELL, y: row * CELL, width: cols * CELL, height: rows * CELL });
const make = (box: ReturnType<typeof px>, text: string, font: Font, over: Partial<TextPart> = {}): TextPart => ({ id: partId(), sheet: 0, kind: "text", ...box, text, font, h: "left", v: "center", fill: null, border: {}, ...over });
/** 文字の大きさから、要る行数を出す */
const rowsFor = (size: number, lines: number) => Math.ceil((size * 1.35 * lines * 4) / 3 / CELL);

const title = (t: Theme, col: number, row: number, cols: number, h: "left" | "center") =>
  make(px(row, col, rowsFor(t.cover.titleSize, 2), cols), "{{title}}", { size: t.cover.titleSize, bold: true, color: t.cover.titleColor }, { h, v: "bottom" });

export function stampPart(t: Pick<Look, "table">, box: ReturnType<typeof px>, names: string[], dated = false): StampPart {
  return { id: partId(), sheet: 0, kind: "stamps", ...box, names, dated, font: { size: 9, color: t.table.headColor }, fill: t.table.headFill, edge: { line: t.table.line, color: t.table.lineColor } };
}

export function coverParts(t: Theme, columns: number, rows: number): Part[] {
  const look = t.cover, { layout } = look, M = 2;
  const from = layout === "side" ? 6 : layout === "band" ? 3 : layout === "formal" ? 3 : M;
  const cols = columns - from - (layout === "formal" ? 3 : M), h = layout === "center" || layout === "formal" ? "center" : "left";
  const at = Math.floor(rows * { center: 0.27, formal: 0.2, band: 0.2, side: 0.24, plain: 0.24 }[layout]);
  const head = title(t, from, at, cols, h), th = head.height / CELL, sh = rowsFor(look.subtitleSize, 1) + 1, height = th + sh;
  const sub = make(px(at + th, from, sh, cols), "{{subtitle}}", { size: look.subtitleSize, color: look.subtitleColor }, { h });
  const client = make(px(Math.max(0, layout === "center" ? Math.min(6, at - 4) : layout === "band" ? Math.min(4, at - 5) : Math.min(4, at - 3)), from, 2, cols), "{{client}}", { size: 14, color: t.text.color });
  const line = look.line && { line: look.line, color: look.lineColor };
  const blank = (row: number, col: number, r: number, c: number, fill: string | null, border: Border = {}) => make(px(row, col, r, c), "", {}, { fill, border });
  const names = look.approval;
  const facts = (row: number, col: number, width: number, label: number, style: Partial<TextPart>, labelFont: Font, fill: string | null): Part[] =>
    (["document_id", "version", "date", "author"] as const).map((key, i) => make(px(row + i * 2, col, 2, width), `{{${key}}}`, { size: t.text.size, color: t.text.color }, { ...style, label: { text: t.labels.coverInfo[i]!, width: label * CELL, font: labelFont, fill } }));
  const rule = { line: t.table.line, color: t.table.lineColor };

  if (layout === "center") {
    const low = Math.floor(rows * 0.6);
    return [
      ...(line ? [blank(at - 1, M, height + 2, cols, null, framed("rows", line))] : []),
      make(px(2, columns - 16, 1, 15), t.labels.documentId, { size: t.text.size, color: t.text.color }, { h: "right" }), client, head, sub,
      ...[t.labels.version, "{{date}}", "{{author}}"].map((text, i) => make(px(low + i * 2, M, 1, cols), text, { size: 12, color: t.text.color }, { h: "center" })),
      ...(names.length ? [stampPart(t, px(rows - 8, columns - M - names.length * 4, 5, names.length * 4), names)] : []),
    ];
  }
  if (layout === "formal") {
    const w = 6, row = Math.max(at + height + 4, Math.floor(rows * 0.5)), left = Math.floor((columns - 24) / 2);
    const wide = row + 8 + 7 > rows - 4; // 横向きの紙では、表と押印欄を横に並べる
    const list = wide ? [rows - 4 - 8, 3] : [row, left];
    return [
      ...(line ? [blank(1, 1, rows - 2, columns - 2, null, framed("box", line))] : []), client, head, sub,
      ...facts(list[0]!, list[1]!, 24, 7, { border: framed("box", rule) }, { size: t.text.size, color: t.table.headColor }, t.table.headFill),
      ...(names.length ? [stampPart(t, px(rows - 10, columns - 3 - names.length * w, 6, names.length * w), names, true)] : []),
    ];
  }
  const boxes = layout === "band" ? [blank(at - 2, 0, height + 4, columns, look.fill), blank(at + height + 2, 0, 1, columns, look.accent)]
    : layout === "side" ? [blank(0, 0, rows, 3, look.fill), blank(at, 0, height, 3, look.accent)]
    : line ? [blank(at - 1, from, 1, 5, null, framed("bottom", line))] : [];
  return [
    ...boxes, client, head, sub,
    ...facts(rows - 10, from, 20, 5, { border: framed("rows", rule) }, { size: 9, color: look.lineColor }, null),
    ...(names.length ? [stampPart(t, px(rows - 7, columns - M - names.length * 4, 5, names.length * 4), names)] : []),
  ];
}

/** 毎ページの上に付く枠の、初めの形。文書名、文書番号、版、日付を2段に並べる */
export function frameParts(look: Look, sheet: number, columns: number): { frame: number; parts: Part[] } {
  const rule = { line: look.table.line, color: look.table.lineColor }, right = 13, left = columns - right, label = 4;
  const cell = (row: number, col: number, rows: number, cols: number, name: string, key: string): Part => ({
    ...make(px(row, col, rows, cols), `{{${key}}}`, { size: look.size, color: look.color }, { border: framed("box", rule) }), sheet,
    label: { text: name, width: label * CELL, font: { size: 9, color: look.table.headColor }, fill: look.table.headFill },
  });
  return { frame: 3, parts: [cell(0, 0, 2, left, "文書名", "title"), cell(0, left, 1, right, "文書番号", "document_id"), cell(1, left, 1, right, "版", "version")] };
}

// ---- 色をまとめて変える

type Hsl = [number, number, number];
function hsl(hex: string): Hsl {
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255) as Hsl;
  const max = Math.max(r, g, b), min = Math.min(r, g, b), d = max - min, l = (max + min) / 2;
  if (!d) return [0, 0, l];
  const h = max === r ? ((g - b) / d + 6) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h * 60, d / (1 - Math.abs(2 * l - 1)), l];
}
function hex([h, s, l]: Hsl): string {
  const c = (n: number) => { const k = (n + h / 30) % 12; return l - s * Math.min(l, 1 - l) * Math.max(-1, Math.min(k - 3, 9 - k, 1)); };
  return [0, 8, 4].map((n) => Math.round(Math.min(1, Math.max(0, c(n))) * 255).toString(16).padStart(2, "0").toUpperCase()).join("");
}

/** 今のテーマカラー。章の見出しの塗り、なければ文字の色 */
export const mainColor = ({ look }: Plan): string => look.headings[0].fill ?? look.headings[0].color;

/** テーマカラーを変え、同じ系統の薄い色や差し色も、明るさを保ったまま合わせる */
export function recolor(plan: Plan, to: string): void {
  const from = mainColor(plan), a = hsl(from), b = hsl(to), gray = a[1] < 0.08;
  if (from === to) return;
  const swap = (color: string): string => {
    if (color === from) return to;
    const c = hsl(color);
    if (gray || c[1] < 0.08) return color;
    return hex([(c[0] + b[0] - a[0] + 360) % 360, Math.min(1, (c[1] * b[1]) / a[1]), c[2]]);
  };
  const walk = (v: unknown, key = ""): unknown => {
    if (v instanceof Uint8Array) return v;
    if (Array.isArray(v)) return v.map((x) => walk(x, key));
    if (typeof v === "object" && v !== null) return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, ["alerts", "link", "text", "samples"].includes(k) && typeof x === "object" ? x : walk(x, k)]));
    if (typeof v !== "string" || key === "text") return v;
    return /^#[0-9A-F]{6}$/i.test(v) ? `#${swap(v.slice(1).toUpperCase())}` : /color|fill|accent/i.test(key) && /^[0-9A-F]{6}$/i.test(v) ? swap(v.toUpperCase()) : v;
  };
  const { look } = plan, { color } = look;
  if (gray) { // 白黒のテーマでは、本文と同じ黒まで変えないように、見出しと題と線だけを変える
    look.headings = walk(look.headings) as Look["headings"];
    look.titles = walk(look.titles) as Look["titles"];
    for (const p of plan.parts) {
      if (p.kind === "text") { if (p.text.includes("{{title}}")) p.font = walk(p.font) as Font; p.border = walk(p.border) as Border; p.fill = walk(p.fill, "fill") as string | null; }
    }
    const cover = plan.base?.cover as Theme["cover"] | undefined;
    if (cover) plan.base = { ...plan.base, cover: { ...cover, titleColor: swap(cover.titleColor), lineColor: swap(cover.lineColor) } };
    return;
  }
  plan.look = { ...(walk(look) as Look), color };
  plan.parts = walk(plan.parts) as Part[];
  if (plan.base) plan.base = walk(plan.base) as Json;
}

/** 縦に接しているパーツのまとまりを保ち、まとまりの間の空きだけを、新しい高さに合わせて伸び縮みさせる。置けないほど低ければ undefined */
function squeeze(parts: Part[], from: number, to: number): Map<Part, number> | undefined {
  const groups: { top: number; bottom: number; list: Part[] }[] = [];
  for (const p of [...parts].sort((a, b) => a.y - b.y)) {
    const g = groups.at(-1);
    if (g && p.y <= g.bottom) { g.list.push(p); g.bottom = Math.max(g.bottom, p.y + p.height); } else groups.push({ top: p.y, bottom: p.y + p.height, list: [p] });
  }
  const used = groups.reduce((n, g) => n + g.bottom - g.top, 0), rate = (to - used) / Math.max(1, from - used);
  if (rate < 0) return undefined;
  const moved = new Map<Part, number>();
  let end = 0, y = 0;
  for (const g of groups) {
    const top = Math.max(y, y + Math.floor(((g.top - end) * rate) / CELL) * CELL);
    for (const p of g.list) moved.set(p, top + p.y - g.top);
    end = g.bottom; y = top + g.bottom - g.top;
  }
  return moved;
}

/** 用紙の向きを変え、パーツをほぼ同じ割合の位置へ移す */
export function turn(form: Form, plan: Plan, orientation: Orientation): Form {
  const next = blankForm(orientation, form.sheets[0]!.gridlines), snap = (v: number) => Math.round(v / CELL) * CELL;
  for (const s of form.sheets.slice(2)) next.sheets.push({ ...structuredClone(next.sheets[1]!), name: s.name }); // セクションだけの枠
  const [a, b] = [form.sheets[0]!, next.sheets[0]!], width = b.colPx.length * CELL, height = b.rowPx.length * CELL;
  const oldWidth = a.colPx.length * CELL, oldHeight = a.rowPx.length * CELL, kx = width / oldWidth;
  const was = new Map(plan.parts.map((p) => [p, { x: p.x, y: p.y, width: p.width, height: p.height }]));
  const tall = (p: Part) => p.sheet === 0 && p.height > oldHeight / 2, wide = (p: Part) => p.width > oldWidth / 2;
  const ys = squeeze(plan.parts.filter((p) => p.sheet === 0 && !tall(p)), oldHeight, height);
  for (const p of plan.parts) {
    const right = p.x + p.width > oldWidth * 0.8 && !wide(p); // 右に寄せたものは、右からの空きを保つ
    if (tall(p)) p.height = Math.max(CELL, height - (oldHeight - p.height));
    else if (p.sheet === 0) p.y = ys?.get(p) ?? snap((p.y * height) / oldHeight);
    if (wide(p)) p.width = Math.max(CELL, width - (oldWidth - p.width));
    else p.x = right ? width - (oldWidth - p.x) : p.x < oldWidth * 0.2 ? p.x : snap((p.x + p.width / 2) * kx - p.width / 2); // 左に寄せたものは左の空きを、ほかは中心の割合を保つ
  }
  // 横に並んでいたものが並びきらなければ、下へ送る
  const row = plan.parts.filter((p) => !wide(p) && !tall(p) && p.sheet === 0).sort((p, q) => was.get(p)!.x - was.get(q)!.x);
  row.forEach((q, i) => {
    const before = row.slice(0, i).filter((p) => !overlap(was.get(p)!, was.get(q)!)).sort((p, r) => p.y - r.y);
    if (before.some((p) => overlap(p, q))) q.y = Math.max(...before.filter((p) => p.x < q.x + q.width && q.x < p.x + p.width).map((p) => p.y + p.height)) + CELL;
  });
  for (const p of plan.parts) Object.assign(p, clamp(p, width, height));
  delete plan.area[0];
  if (plan.base) plan.base = { ...plan.base, page: { ...(plan.base.page as Json), orientation } };
  return next;
}
