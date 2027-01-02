// 決めごと(Plan)と様式から、Masugrid のテーマ一式(theme.yaml と template.xlsx)を作る。
import { modeOf, onCover, ownBands, type Bar } from "./bands.ts";
import { historySection } from "./sections.ts";
import { nest } from "./manuscript.ts";
import { stringify } from "yaml";
import { writeXlsx, type Border, type Cell, type Edge, type SheetData, type Style } from "../masugrid/src/xlsx.ts";
import { givenOf, itemId, rowsIn, type Plan } from "./guess.ts";
import { isMap, patch, type Json } from "./patch.ts";
import { KEYS, exampleOf, labelOf, used } from "./keys.ts";
import { current, expand, layered, pagePx } from "./parts.ts";
import { at, cellText, common, edges, gridColumns, isEven, isWatermark, MARGINS, PAPERS, sidesOf, starts, sum, type Form, type FormSheet, type Range, type Shape } from "./read.ts";

export interface Kit {
  template: Uint8Array; theme: string; sample: string;
  /** theme.yaml に書いた設定 */
  data: Json;
  /** 元の様式と違うところ、写せなかったもの */
  notes: string[];
  /** 置けなかったパーツの id */
  lost: string[];
}

export const TEMPLATE = "template.xlsx";
export const COVER = "表紙", BODY = "様式";

export function build(form: Form, plan: Plan): Kit {
  const notes: string[] = [], lost: string[] = [];
  const sheets: SheetData[] = [];
  const cover = form.sheets[plan.cover], body = form.sheets[plan.body];
  if (cover) sheets.push(coverSheet(form, onCover(plan), notes, lost));
  let width = form.sheets[0]!.orientation === "landscape" && plan.base ? 58 : 38; // 枠を使わないときの、標準の幅
  if (body) {
    const data = bodySheet(form, plan, notes, lost);
    width = data.merges.at(-1)!.cols;
    sheets.push(data);
  }
  for (const [name, b] of ownBands(plan)) { // セクションだけの枠。雛形のシートを1枚ずつ足す
    const s = form.sheets[b.sheet ?? -1];
    if (!s) continue;
    const data = bodySheet(form, { ...plan, body: b.sheet!, frame: b.frame!, bars: b.bars }, notes, lost, s.name), wide = data.merges.at(-1)!.cols;
    if (wide < 20) throw new Error(`「${name}」の本文の幅が、20セルより狭くなります`);
    sheets.push(data);
  }
  if (!sheets.length) { // 雛形のシートがないと Excel として開けないので、使わない空のシートを入れておく
    if (!plan.base) throw new Error("表紙かヘッダーフッターの枠にするシートを、1枚は選んでください");
    sheets.push(sheetData("空", { ...form.sheets[0]!, name: "空" }, { cells: new Map(), merges: [], pictures: [], colPx: [20], rowPx: [20] }, 0));
  }
  const { look } = plan, data = themeData(form, plan, width, notes);
  return {
    template: writeXlsx(sheets, { font: { name: look.font, size: look.size, color: look.color }, title: plan.name, author: "" }),
    theme: themeYaml(form, plan, data), data, sample: sampleDocument(form, plan), notes: [...new Set(notes)], lost,
  };
}

// ---- シート

type Work = Pick<FormSheet, "cells" | "merges" | "colPx" | "rowPx" | "pictures">;

/** 変数を入れたあとの、セルの中身。項目に置き換えないセルは、文字ごとの書式も残す */
function filled(s: FormSheet, sheet: number, plan: Plan, rows: number): Work {
  const cells = new Map<string, Cell>();
  for (const [k, c] of s.cells) {
    if (at(k)[0] >= rows) continue;
    const own = plan.texts[`${sheet}/${k}`];
    cells.set(k, { value: own ?? c.value, style: c.style });
  }
  for (const [id, text] of Object.entries(plan.texts)) {
    const [n, k] = id.split("/") as [string, string];
    if (Number(n) === sheet && !k.startsWith("box") && at(k)[0] < rows && at(k)[1] < s.colPx.length && !plan.gone.includes(id) && !cells.has(k)) cells.set(k, { value: text, style: {} });
  }
  return { cells, merges: s.merges.filter((m) => m.row + m.rows <= rows), colPx: s.colPx, rowPx: s.rowPx.slice(0, rows), pictures: s.pictures.filter((p) => p.row < rows) };
}

/** パーツのうち画像を、シートに貼る */
function pin(w: Work, plan: Plan, sheet: number): void {
  const xs = starts(w.colPx), ys = starts(w.rowPx);
  for (const p of plan.parts) {
    if (p.kind !== "image" || p.sheet !== sheet || p.y >= ys.at(-1)!) continue;
    const col = Math.max(0, xs.slice(0, -1).findLastIndex((v) => v <= p.x)), row = Math.max(0, ys.slice(0, -1).findLastIndex((v) => v <= p.y));
    w.pictures = [...w.pictures, { col, row, offsetX: p.x - xs[col]!, offsetY: p.y - ys[row]!, width: p.width, height: p.height, data: p.data, ext: p.ext, alt: p.alt }];
  }
}

function coverSheet(form: Form, plan: Plan, notes: string[], gone: string[]): SheetData {
  const s = current(form, plan, plan.cover)!;
  let w = filled(s, plan.cover, plan, s.rowPx.length);
  const shapes = place(s, plan.cover, plan, s.rowPx.length, notes);
  // 表紙はセルの大きさがそろっていなくてよいので、テキストボックスの端に合わせてセルを切り足す
  w = recut(w, cuts(starts(w.colPx), shapes.flatMap(({ x }) => [x.x, x.x + x.width])), cuts(starts(w.rowPx), shapes.flatMap(({ x }) => [x.y, x.y + x.height])));
  for (const x of layered(shapes)) if (!putShape(w, x, s.name, notes) && x.id) gone.push(x.id);
  pin(w, plan, plan.cover);
  unable(s, notes);
  return sheetData(COVER, s, w, 0);
}

function bodySheet(form: Form, plan: Plan, notes: string[], gone: string[], name = BODY): SheetData {
  const s = current(form, plan, plan.body)!;
  if (plan.bars) { s.header = bar(plan.bars.header, plan); s.footer = bar(plan.bars.footer, plan); }
  const frame = Math.min(plan.frame, s.rowPx.length);
  let w = filled(s, plan.body, plan, frame);
  const cut = s.merges.filter((m) => m.row < frame && m.row + m.rows > frame);
  if (cut.length) notes.push(`「${s.name}」の枠の行数が、結合したセルの途中で終わっています。枠の行数を変更してください`);
  let left = plan.left, right = plan.right;
  if (!isEven(s)) {
    const total = s.colPx.reduce((a, b) => a + b, 0);
    const n = gridColumns(s);
    const xs = starts(s.colPx), grid = Array.from({ length: n + 1 }, (_, i) => (total * i) / n);
    left = Math.round((xs[Math.min(left, xs.length - 1)]! / total) * n);
    right = Math.max(right ? 1 : 0, n - Math.round((xs[Math.max(0, xs.length - 1 - right)]! / total) * n));
    w = recut(w, grid.map(Math.round), starts(w.rowPx));
    w.colPx = Array.from({ length: n }, () => Math.round(total / n));
    notes.push(`「${s.name}」は列の幅がそろっていないので、${w.colPx[0]}px のグリッドに変換しました。縦の線が最大 ${Math.ceil(total / n / 2)}px ずれます`);
  }
  for (const x of layered(place(s, plan.body, plan, frame, notes))) if (!putShape(w, x, s.name, notes) && x.id) gone.push(x.id);
  gone.push(...plan.parts.filter((p) => p.sheet === plan.body && p.y >= starts(s.rowPx)[frame]! - 2).map((p) => p.id));
  pin(w, plan, plan.body);

  // {{body}} の行。高さは本文の1行になるので、元の様式の本文の行に合わせる
  const cols = w.colPx.length;
  const usual = common(s.rowPx.slice(frame)) ?? 20, least = Math.ceil((plan.look.size * 1.35 * 4) / 3), most = Math.floor(pageHeight(s, w) / 21);
  const px = Math.max(least, Math.min(usual, most));
  if (least > most) throw new Error("1ページに本文が20行入りません。本文のテキストを小さくするか、枠の行数を減らしてください");
  if (px !== usual) notes.push(`本文の1行の高さを、元の ${usual}px から ${px}px に変えました。${px > usual ? "テキストが欠けないようにするためです" : "1ページに20行以上入れるためです"}`);
  const width = cols - left - right;
  if (width < 20) throw new Error(`本文の幅が ${width} セルしかありません。20セル以上になるように、本文の左右の余白を減らしてください`);
  const rowsBelow = 3;
  w.rowPx = [...w.rowPx, ...Array.from({ length: rowsBelow }, () => px)];
  w.cells.set(`${frame},${left}`, { value: "{{body}}", style: { font: { name: plan.look.font, size: plan.look.size, color: plan.look.color }, v: "center" } });
  w.merges.push({ row: frame, col: left, rows: 1, cols: width });
  // 本文の枠線。左右と下の線は、{{body}} の行と最後の行から読まれる
  const { left: sideL, right: sideR, bottom } = plan.sides?.[plan.body] ?? sidesOf(s, frame);
  for (let r = frame; r < frame + rowsBelow; r++) {
    if (sideL) line(w.cells, r, 0, { left: sideL });
    if (sideR) line(w.cells, r, cols - 1, { right: sideR });
  }
  if (bottom) for (let c = 0; c < cols; c++) line(w.cells, frame + rowsBelow - 1, c, { bottom });
  unable(s, notes);
  if (!PAPERS[s.paper]) notes.push(`「${s.name}」の用紙サイズには対応していないので、A4 にします`);
  return sheetData(name, s, w, frame);
}

/** 1ページの中で、枠を除いて本文に使える高さ(px) */
const pageHeight = (s: FormSheet, w: Work) => pagePx(s, w.colPx) - sum(w.rowPx);
/** ヘッダーとフッターの書き方。Masugrid がテーマの header と footer から作るものにそろえる */
const bar = (b: Bar, plan: Plan) => ([["L", b.left], ["C", b.center], ["R", b.right]] as const)
  .filter(([, v]) => v.trim()).map(([k, v]) => `&${k}&"${plan.look.font},標準"&9 ${v.trim().replaceAll("&", "&&")}`).join("") || undefined;
const line = (cells: Map<string, Cell>, r: number, c: number, border: Border) => {
  const old = cells.get(`${r},${c}`);
  cells.set(`${r},${c}`, { value: old?.value, style: { ...old?.style, border: { ...old?.style.border, ...border } } });
};

function sheetData(name: string, s: FormSheet, w: Work, titleRows: number): SheetData {
  const cellW = common(w.colPx)!, cellH = common(w.rowPx)!;
  return {
    name, rowCount: w.rowPx.length, cells: w.cells, merges: w.merges, pictures: w.pictures, links: [], breaks: [], firstPage: 1,
    header: s.header, footer: s.footer,
    layout: {
      columns: w.colPx.length, cellW, cellH, colPx: w.colPx, rowPx: w.rowPx, titleRows, gridlines: s.gridlines,
      orientation: s.orientation, paper: PAPERS[s.paper] ? s.paper : 9, margins: s.margins ?? MARGINS,
    },
  };
}

function unable(s: FormSheet, notes: string[]): void {
  const { charts, images, validations, conditional, comments } = s.lost;
  const list = [charts && `グラフ ${charts} 個`, images > 0 && `画像 ${images} 個`, validations && "入力規則", conditional && "条件付き書式", comments && "コメント"].filter(Boolean);
  if (list.length) notes.push(`「${s.name}」の${list.join("、")}はインポートできません`);
}

// ---- セルの切り直し

/** セルの境目に、足したい位置を加える。近い境目があれば、そちらに寄せる */
function cuts(lines: number[], extra: number[]): number[] {
  const out = [...lines];
  for (const x of extra) if (x > 0 && x < lines.at(-1)! && !out.some((v) => Math.abs(v - x) < 7)) out.push(Math.round(x));
  return out.sort((a, b) => a - b);
}
const nearest = (lines: number[], x: number) => lines.reduce((best, v, i) => (Math.abs(v - x) < Math.abs(lines[best]! - x) ? i : best), 0);

/** 新しい境目(px)に合わせて、セルを置き直す。境目が増えたところは結合で埋める */
function recut(w: Work, xs: number[], ys: number[]): Work {
  const ox = starts(w.colPx), oy = starts(w.rowPx);
  if (xs.length === ox.length && ys.length === oy.length && xs.every((x, i) => x === ox[i]) && ys.every((y, i) => y === oy[i])) return w;
  const mx = ox.map((x) => nearest(xs, x)), my = oy.map((y) => nearest(ys, y));
  const merged = new Map(w.merges.map((m) => [`${m.row},${m.col}`, m]));
  const covered = new Set<string>();
  for (const m of w.merges) for (let y = 0; y < m.rows; y++) for (let x = 0; x < m.cols; x++) if (x || y) covered.add(`${m.row + y},${m.col + x}`);
  const busy = (r: number, c: number) => covered.has(`${r},${c}`) || merged.has(`${r},${c}`) || Boolean(cellText(w.cells.get(`${r},${c}`)?.value));
  const cells = new Map<string, Cell>();
  const merges: Range[] = [];
  for (const [k, c] of w.cells) {
    if (covered.has(k)) continue;
    const [row, col] = at(k);
    const m = merged.get(k) ?? { row, col, rows: 1, cols: 1 };
    const own = { row: my[m.row]!, col: mx[m.col]!, rows: my[m.row + m.rows]! - my[m.row]!, cols: mx[m.col + m.cols]! - mx[m.col]! };
    if (own.rows < 1 || own.cols < 1) continue;
    const e = edges(w, m);
    const { border: _, ...rest } = c.style;
    paint(cells, own, rest, e);
    const text = cellText(c.value);
    if (text) cells.set(`${own.row},${own.col}`, { value: c.value, style: cells.get(`${own.row},${own.col}`)!.style });
    let to = own.cols;
    if (text && !merged.has(k) && !c.style.wrap && c.style.h !== "center" && c.style.h !== "right") {
      // Excel では、結合していないセルの文字は、右が空いていればはみ出して見える。結合すると切れるので、要る幅まで広げる
      const need = [...text].reduce((n, ch) => n + (/[ -~｡-ﾟ]/.test(ch) ? 0.55 : 1), 0) * (c.style.font?.size ?? 11) * 1.34 + 6;
      for (let x = col + 1; x < w.colPx.length && xs[own.col + to]! - xs[own.col]! < need && !busy(row, x); x++) to = mx[x + 1]! - own.col;
    }
    if ((text || merged.has(k)) && (own.rows > 1 || to > 1)) merges.push({ ...own, cols: to });
  }
  const pictures = w.pictures.map((p) => {
    const x = ox[p.col]! + p.offsetX, y = oy[p.row]! + (p.offsetY ?? 0);
    const col = Math.max(0, xs.findLastIndex((v) => v <= x)), row = Math.max(0, ys.findLastIndex((v) => v <= y));
    return { ...p, col, row, offsetX: x - xs[col]!, offsetY: y - ys[row]! };
  });
  const gaps = (v: number[]) => v.slice(1).map((x, i) => x - v[i]!);
  return { cells, merges, colPx: gaps(xs), rowPx: gaps(ys), pictures };
}

/** 範囲の全部のセルに書式を付け、外周にだけ罫線を引く */
function paint(cells: Map<string, Cell>, r: Range, style: Style, e: Border): void {
  for (let y = 0; y < r.rows; y++) for (let x = 0; x < r.cols; x++) {
    const border: Border = {};
    if (x === 0 && e.left) border.left = e.left;
    if (y === 0 && e.top) border.top = e.top;
    if (x === r.cols - 1 && e.right) border.right = e.right;
    if (y === r.rows - 1 && e.bottom) border.bottom = e.bottom;
    const k = `${r.row + y},${r.col + x}`;
    if (Object.keys(border).length || style.fill || (x === 0 && y === 0)) cells.set(k, { style: { ...style, ...(Object.keys(border).length ? { border } : {}) } });
  }
}

// ---- テキストボックス

interface Placed { x: Shape; text: string; id?: string }

function place(s: FormSheet, sheet: number, plan: Plan, rows: number, notes: string[]): Placed[] {
  const bottom = starts(s.rowPx)[rows]!;
  let skipped = 0;
  const out: Placed[] = [];
  s.shapes.forEach((x, i) => {
    if (x.y >= bottom - 2 || plan.gone.includes(itemId(sheet, i))) return;
    const rule = !x.text && x.line && (x.height < 3 || x.width < 3);
    if (isWatermark(x)) { notes.push(`「${s.name}」の透かしのようなテキスト「${short(x.text)}」はインポートしません`); return; }
    if (!x.plain && !rule) { skipped++; return; }
    out.push({ x, text: plan.texts[itemId(sheet, i)] ?? x.text });
  });
  for (const p of plan.parts) if (p.sheet === sheet && p.y < bottom - 2) for (const x of expand(p, s)) out.push({ x, text: x.text, id: p.id });
  if (skipped) notes.push(`「${s.name}」の、四角と直線のほかの図形 ${skipped} 個はインポートできません`);
  return out;
}

const edgeOf = (l: NonNullable<Shape["line"]>): Edge => ({ line: l.width >= 2.2 ? "thick" : l.width >= 1.2 ? "medium" : "thin", color: l.color });

/** 図形をセルに置き直す。置けなければ false */
function putShape(w: Work, { x, text }: Placed, sheet: string, notes: string[]): boolean {
  const xs = starts(w.colPx), ys = starts(w.rowPx);
  const [c1, c2, r1, r2] = [nearest(xs, x.x), nearest(xs, x.x + x.width), nearest(ys, x.y), nearest(ys, x.y + x.height)];
  const e = x.line && edgeOf(x.line);
  if (!text && e && (r1 === r2 || c1 === c2)) { // 直線
    if (r1 === r2) for (let c = c1; c < c2; c++) line(w.cells, Math.max(0, r1 - 1), c, r1 ? { bottom: e } : { top: e });
    else for (let r = r1; r < r2; r++) line(w.cells, r, Math.max(0, c1 - 1), c1 ? { right: e } : { left: e });
    return true;
  }
  const r: Range = { row: r1, col: c1, rows: Math.max(1, r2 - r1), cols: Math.max(1, c2 - c1) };
  if (r.col + r.cols > w.colPx.length || r.row + r.rows > w.rowPx.length) { notes.push(`「${sheet}」の、端からはみ出した図形${text ? `「${short(text)}」` : ""}はインポートできません`); return false; }
  const name = text ? `テキスト「${short(text)}」` : "四角い図形";
  const over = (m: Range) => m.row < r.row + r.rows && m.row + m.rows > r.row && m.col < r.col + r.cols && m.col + m.cols > r.col;
  if (text) {
    const hit = w.merges.some((m) => over(m) && cellText(w.cells.get(`${m.row},${m.col}`)?.value)) ||
      [...w.cells].some(([k, c]) => { const [row, col] = at(k); return cellText(c.value) && over({ row, col, rows: 1, cols: 1 }); });
    if (hit) { notes.push(`「${sheet}」の${name}は、ほかのテキストと重なっているのでインポートできません`); return false; }
    w.merges = w.merges.filter((m) => !over(m));
  } else if (x.fill && w.merges.some((m) => over(m) && !w.cells.get(`${m.row},${m.col}`)?.style.fill && (m.row < r.row || m.col < r.col || m.row + m.rows > r.row + r.rows || m.col + m.cols > r.col + r.cols))) {
    notes.push(`「${sheet}」の塗った四角の端に、テキストのパーツが重なっています。Excel では、テキスト部分の塗りが抜けます`);
  }
  const box: Border = x.border ?? (e ? { left: e, top: e, right: e, bottom: e } : {});
  if (!text) { // 文字のない四角は、中のセルを残して外周だけ引く
    const put = (row: number, col: number, d: "left" | "top" | "right" | "bottom") => {
      if (!box[d]) return;
      const [r0, c0] = [row + (d === "bottom" ? 1 : 0), col + (d === "right" ? 1 : 0)], flat = d === "top" || d === "bottom"; // 境目の位置
      if (x.soft) {
        const fills = (flat ? [[r0 - 1, col], [r0, col]] : [[row, c0 - 1], [row, c0]]).map(([y, c]) => w.cells.get(`${y},${c}`)?.style.fill);
        if (fills[0] && fills[1]) return; // 上に重なる塗りの中には線を出さない
        if (edges(w, { row, col, rows: 1, cols: 1 })[d]) return;
        if (w.merges.some((m) => (flat ? r0 > m.row && r0 < m.row + m.rows && col >= m.col && col < m.col + m.cols : c0 > m.col && c0 < m.col + m.cols && row >= m.row && row < m.row + m.rows))) return;
      }
      line(w.cells, row, col, { [d]: box[d] });
    };
    for (let c = r.col; c < r.col + r.cols; c++) { put(r.row, c, "top"); put(r.row + r.rows - 1, c, "bottom"); }
    for (let y = r.row; y < r.row + r.rows; y++) { put(y, r.col, "left"); put(y, r.col + r.cols - 1, "right"); }
    if (x.fill) for (let y = 0; y < r.rows; y++) for (let c = 0; c < r.cols; c++) {
      const k = `${r.row + y},${r.col + c}`, old = w.cells.get(k);
      w.cells.set(k, { value: old?.value, style: { ...old?.style, fill: old?.style.fill ?? x.fill } });
    }
    return true;
  }
  // 下にあるセルの塗りと、外周の罫線は残す。文字のところだけ白く抜けないようにする
  const under = edges(w, r), fill = x.fill ?? w.cells.get(`${r.row},${r.col}`)?.style.fill;
  paint(w.cells, r, { font: x.font, fill, h: x.h, v: x.v, wrap: true, rotation: x.rotation, ...(x.indent ? { indent: x.indent } : {}) }, { left: box.left ?? under.left, top: box.top ?? under.top, right: box.right ?? under.right, bottom: box.bottom ?? under.bottom });
  w.cells.set(`${r.row},${r.col}`, { value: text, style: w.cells.get(`${r.row},${r.col}`)!.style });
  if (r.rows > 1 || r.cols > 1) w.merges.push(r);
  return true;
}
const short = (s: string) => { const t = s.replace(/\s+/g, " ").trim(); return t.length > 16 ? `${t.slice(0, 16)}…` : t; };

// ---- theme.yaml

/** width は、本文の幅(セル) */
export function themeData(form: Form, plan: Plan, width: number, notes: string[]): Json {
  const { look } = plan;
  let columns = look.history.columns;
  const over = (columns ?? []).reduce((n, c) => n + (c.width ?? 1), 0) - width;
  if (columns && over > 0) { // 本文の幅に入らない分は、いちばん広い列から引く
    const widest = columns.reduce((a, b) => ((b.width ?? 1) > (a.width ?? 1) ? b : a));
    if ((widest.width ?? 1) - over < 3) throw new Error("変更履歴の列が、本文の幅に入りません。列の幅を小さくしてください");
    columns = columns.map((c) => (c === widest ? { ...c, width: c.width! - over } : c));
    if (look.history.use) notes.push(`変更履歴の「${widest.label}」の列を、本文の幅に入るように ${over} セル狭めました`);
  }
  const heading = (h: Plan["look"]["headings"][number]) => ({
    size: h.size, bold: h.bold, color: h.color, fill: h.fill, line: h.line, lineColor: h.lineColor, rows: h.rows, barColor: h.barColor, indent: h.indent,
  });
  const below = { size: look.size, bold: false, color: look.color };
  const { extends: parent = "standard", cover: _, ...base } = givenOf(plan) ?? {}; // 表紙は雛形にあるので、cover は書かない
  const kept = (base.headings ?? {}) as Record<string, object>;
  const under = (level: "h4" | "h5" | "h6") => (plan.base ? { ...kept[level], color: (kept[level] as { color?: string } | undefined)?.color ?? look.color } : { ...below, ...kept[level] });
  const out = merge(base, {
    name: plan.name, extends: parent, excelTemplate: TEMPLATE,
    text: { font: look.font, size: look.size, color: look.color },
    headings: { h1: heading(look.headings[0]), h2: heading(look.headings[1]), h3: heading(look.headings[2]), h4: under("h4"), h5: under("h5"), h6: under("h6") },
    titles: { size: look.titles.size, color: look.titles.color, align: look.titles.align },
    table: { ...look.table },
    sheets: { cover: form.sheets[plan.cover] !== undefined, revisions: look.history.use, toc: look.toc.use },
    ...(look.history.use && columns ? { revisions: { rows: look.history.rows, columns } } : {}),
    labels: { cover: COVER, revisions: look.history.label, toc: look.toc.label },
    ...plan.bars,
  });
  if (plan.sections) { if (Object.keys(plan.sections).length) out.sections = plan.sections as Json; else delete out.sections; }
  for (const name of Object.keys(plan.bands ?? {})) { // ヘッダーフッター。継承しているものは書かない
    const over = bandData(form, plan, name);
    if (name === "cover") { if (Object.keys(over).length) out.cover = over; continue; }
    const all = { ...(out.sections as Json | undefined) }, look = { ...(all[name] as Json | undefined), ...over };
    if (Object.keys(over).length) out.sections = { ...all, [name]: look };
  }
  return out;
}
/** ヘッダーフッターの書き方。表紙の初めは「なし」、ほかの初めは「継承」なので、そのときは書かない */
function bandData(form: Form, plan: Plan, name: string): Json {
  const mode = modeOf(plan, name), b = plan.bands![name]!, cover = name === "cover";
  if (cover && mode === "none") { const s = form.sheets[plan.cover]; return s?.header || s?.footer ? { header: false, footer: false } : {}; }
  if (!cover && mode === "default") return {};
  if (mode === "default") return { header: "default", footer: "default" };
  if (mode === "none") return { header: false, footer: false, frame: false };
  const sheet = form.sheets[b.sheet ?? -1];
  return { ...b.bars, ...(!cover && { frame: sheet ? sheet.name : false }) };
}

function themeYaml(form: Form, plan: Plan, theme: Json): string {
  const keys = placeholders(form, plan);
  const head = [
    `Masugrid のテーマ。${TEMPLATE} と同じ場所に置いて使う。`,
    ...(keys.length ? ["原稿の front matter に書く変数:", ...stringify(nest(Object.fromEntries(keys.map((k) => [k, labelOf(k)]))), { lineWidth: 0 }).trimEnd().split("\n").map((l) => `  ${l}`)] : []),
  ].map((l) => `# ${l}\n`).join("");
  const { text, data, follows = [] } = plan.yaml ?? {}, h1 = (theme.headings as Json).h1 as Json;
  const own = text !== undefined && patch(text, follows.length ? merge(data!, { titles: Object.fromEntries(follows.map((k) => [k, h1[k]])) }) : data!, theme);
  return own ? own.replace(HEAD, head) : head + stringify(theme, { lineWidth: 0 });
}
/** Studio が先頭に書く説明。変数を足し引きしたら、手で直した YAML でも書き直す */
const HEAD = /^# Masugrid のテーマ。.*\n(?:# 原稿の front matter に書く変数:\n(?:#   .*\n)*)?/;

export { isMap, type Json };
/** もとの設定に、画面で決めたことを重ねる。読みやすいように、名前とつなぎ先を先頭にそろえる */
export function merge(base: Json, over: Json): Json {
  const out: Json = {};
  for (const k of new Set([...Object.keys(over), ...Object.keys(base)])) out[k] = !(k in over) ? base[k] : isMap(over[k]) && isMap(base[k]) ? merge(base[k], over[k]) : over[k];
  return out;
}

/** 雛形の中で使っている変数の項目。シート名のように自動で入るものは除く */
export function placeholders(form: Form, plan: Plan): string[] {
  const texts: string[] = [];
  for (const sheet of [plan.cover, plan.body, ...ownBands(plan).map(([, b]) => b.sheet ?? -1)]) {
    const s = current(form, plan, sheet);
    if (!s) continue;
    const rows = sheet === plan.cover ? s.rowPx.length : rowsIn(form, plan, sheet);
    for (const { text } of [...filled(s, sheet, plan, rows).cells.values()].map((c) => ({ text: cellText(c.value) }))) texts.push(text);
    for (const p of place(s, sheet, plan, rows, [])) texts.push(p.text);
    if (!plan.bars) texts.push(s.header ?? "", s.footer ?? "");
  }
  for (const bars of [plan.bars, ...ownBands(plan).map(([, b]) => b.bars)]) if (bars) texts.push(...Object.values(bars.header), ...Object.values(bars.footer));
  const keys = new Set(texts.flatMap(used));
  for (const auto of ["sheet", "page", "pages", "body"]) keys.delete(auto);
  const order = ["title", ...KEYS.map((k) => k.key)];
  return [...keys].sort((a, b) => (order.indexOf(a) + 100) % 100 - (order.indexOf(b) + 100) % 100);
}

// ---- サンプル原稿

function sampleDocument(form: Form, plan: Plan): string {
  const { history } = plan.look;
  const value = (k: string) => plan.samples[k] || exampleOf(k);
  const front: Record<string, unknown> = { title: value("title") };
  let log = "";
  for (const k of placeholders(form, plan)) front[k] = value(k);
  if (history.use) {
    const row = (n: number): Record<string, string> => ({
      version: n ? "1.1" : "1.0", date: n ? "2027/01/20" : "2027/01/10", kind: n ? "変更" : "新規", place: n ? "1.1" : "全体",
      description: n ? "用語の表を足した" : "新しく作成", reason: n ? "指摘の反映" : "", author: n ? "山田" : "佐藤", approver: "鈴木", reviewer: "田中",
    });
    const fields = history.columns?.map((c) => c.field).filter((f) => f !== "no") ?? ["version", "date", "author", "description"];
    const columns = history.columns ?? fields.map((field, i) => ({ field, label: ["版", "日付", "担当", "改訂内容"][i]! }));
    log = `${historySection(columns, [row(0), row(1)])}\n\n`;
  }
  return `---\n${stringify(nest(front), { lineWidth: 0 })}---\n\n${log}${SAMPLE}`;
}

const SAMPLE = `# はじめに

## 目的

備品の貸出を、申請から返却まで記録する。この原稿は、作ったテーマの見え方を確かめるためのサンプルです。

## 用語

表: 用語の一覧

| 用語 | 意味 | 備考 |
| --- | --- | --- |
| 備品 | 社内で貸し出す機器と道具 | 消耗品は含めない |
| 申請者 | 備品を借りる人 | 社員だけ |
| 管理者 | 貸出を承認し、返却を確かめる人 | 総務部 |

# 機能

## 貸出の申請

申請者は、次の順で申請する。

1. 借りたい備品を一覧から選ぶ
2. 使う期間と目的を入力する
3. 申請を送る

### 入力の決まり

- 期間は30日まで
- 目的は200文字まで
- 同じ備品は、同時に1件だけ申請できる

### 結果の通知

承認または差し戻しの結果を、申請者にメールで知らせる。

## 返却

返却された備品の状態を確かめ、[表: 用語の一覧]の管理者が返却済みにする。
`;
