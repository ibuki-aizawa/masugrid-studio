// お客様の様式(xlsx)を読む。セルや罫線は Masugrid の readTemplate に任せ、
// Masugrid が写さないもの(テキストボックス、数式、印刷タイトルなど)をここで足す。
import { strFromU8, unzipSync } from "fflate";
import { readTemplate, SpecError, type TemplateSheet } from "../masugrid/src/index.ts";
import type { Border, Cell, Font, Style } from "../masugrid/src/xlsx.ts";
import { deep, kid, kids, parseXml, relId, type Node } from "./xml.ts";

/** セルの範囲。どれも 0 始まり */
export interface Range { row: number; col: number; rows: number; cols: number }

/** テキストボックスや図形。位置は、シートの左上からの px */
export interface Shape {
  x: number; y: number; width: number; height: number;
  text: string; font: Font; h: NonNullable<Style["h"]>; v: NonNullable<Style["v"]>;
  line?: { color: string; width: number }; fill?: string;
  /** 辺ごとの罫線。line より優先する */
  border?: Border; rotation?: number; indent?: number;
  /** 先に引いてある線や、結合したセルの中には引かない */
  soft?: boolean;
  /** 四角か、枠のない文字だけの箱なら true。セルに置き換えられる */
  plain: boolean;
}

export interface FormSheet extends TemplateSheet {
  shapes: Shape[];
  /** 数式の入ったセル。"行,列" から数式を引く */
  formulas: Map<string, string>;
  /** 印刷のときに毎ページの先頭に繰り返す行の数。指定がなければ 0 */
  titleRows: number;
  hidden: boolean;
  /** 写せないもの */
  lost: { charts: number; images: number; validations: boolean; conditional: boolean; comments: boolean };
}
export interface Form { sheets: FormSheet[] }

export const MARGINS = { left: 0.5, right: 0.5, top: 0.8, bottom: 0.7 };
/** Masugrid が扱う用紙の大きさ(インチ、縦置き) */
export const PAPERS: Record<number, readonly [number, number]> = { 1: [8.5, 11], 8: [11.69, 16.54], 9: [8.27, 11.69], 12: [10.12, 14.33], 13: [7.17, 10.12] };
export const sum = (px: number[]) => px.reduce((a, b) => a + b, 0);
/** いちばん多く使われている大きさ */
export function common(px: number[]): number | undefined {
  const n = new Map<number, number>();
  for (const v of px) if (v > 0) n.set(v, (n.get(v) ?? 0) + 1);
  return [...n].sort((a, b) => b[1] - a[1])[0]?.[0];
}
/** パーツを動かすときの1目盛り。セルがそろっていれば1セル、そろっていなければ 10px */
export const gridStep = (s: Pick<FormSheet, "colPx" | "rowPx">) => {
  const step = (px: number[]) => (new Set(px).size === 1 && px[0]! >= 8 ? px[0]! : 10);
  return { x: step(s.colPx), y: step(s.rowPx) };
};

const EMU = 9525;
export const cellText = (v: Cell["value"]): string => (typeof v === "string" ? v : v?.map((r) => r.text).join("") ?? "");
export const at = (key: string) => key.split(",").map(Number) as [number, number];
/** 本文の方眼の列の数。列の幅がそろっていない様式は、約20px の方眼に置き直す */
export function gridColumns(s: Pick<FormSheet, "colPx">): number {
  return isEven(s) ? s.colPx.length : Math.min(160, Math.max(24, Math.round(s.colPx.reduce((a, b) => a + b, 0) / 20)));
}
export const isEven = ({ colPx }: Pick<FormSheet, "colPx">) => new Set(colPx).size === 1 && colPx[0]! >= 14 && colPx[0]! <= 48 && colPx.length <= 160;

/** 「SAMPLE」や「社外秘」のように、キャンバスの上に大きく重ねた飾りの文字 */
export const isWatermark = (x: Shape) => x.text !== "" && !x.line && !x.fill && (x.font.size ?? 0) >= 40;
export const starts = (px: number[]) => px.reduce<number[]>((a, w) => (a.push(a.at(-1)! + w), a), [0]);

/** セルの四辺の罫線。となりのセルの側に引かれているものも見る */
export function edges(s: Pick<TemplateSheet, "cells">, r: Range): Border {
  const b = (row: number, col: number) => s.cells.get(`${row},${col}`)?.style.border;
  const [r2, c2] = [r.row + r.rows - 1, r.col + r.cols - 1];
  return {
    left: b(r.row, r.col)?.left ?? b(r.row, r.col - 1)?.right, top: b(r.row, r.col)?.top ?? b(r.row - 1, r.col)?.bottom,
    right: b(r2, c2)?.right ?? b(r2, c2 + 1)?.left, bottom: b(r2, c2)?.bottom ?? b(r2 + 1, c2)?.top,
  };
}

/** 本文を囲む線 */
export type Sides = Pick<Border, "left" | "right" | "bottom">;
/** 枠のシートで、本文の左右と、紙のいちばん下に引いてある線。frame は枠の行数 */
export function sidesOf(s: FormSheet, frame: number): Sides {
  const at = (row: number, col: number) => edges(s, { row, col, rows: 1, cols: 1 }), last = s.rowPx.length - 1, probe = Math.min(last, frame + 1);
  return { left: at(probe, 0).left, right: at(probe, s.colPx.length - 1).right, bottom: s.rowPx.length > frame + 5 ? at(last, 0).bottom : undefined };
}

export function readForm(data: Uint8Array): Form {
  const { sheets } = readTemplate(data, () => {});
  let zip: Record<string, Uint8Array>;
  try { zip = unzipSync(data, { filter: (f) => /\.(xml|rels)$/.test(f.name) }); } catch { throw new SpecError("Excel を読み込めません"); }
  const xml = (path: string | undefined): Node | undefined => (path && zip[path] ? parseXml(strFromU8(zip[path])).kids[0] : undefined);
  const rels = (part: string): Map<string, { type: string; path: string }> => {
    const dir = part.slice(0, part.lastIndexOf("/") + 1);
    return new Map(kids(xml(`${dir}_rels/${part.slice(dir.length)}.rels`), "Relationship").filter((r) => r.attrs.TargetMode !== "External").map((r) =>
      [r.attrs.Id!, { type: r.attrs.Type ?? "", path: new URL(r.attrs.Target!, `file:///${dir}`).pathname.slice(1) }]));
  };
  const book = xml("xl/workbook.xml");
  const bookRels = rels("xl/workbook.xml");
  const themePath = [...bookRels.values()].find((r) => r.type.endsWith("/theme"))?.path;
  const scheme = kid(xml(themePath), "themeElements", "clrScheme");
  const names = kids(kid(book, "definedNames"), "definedName");

  const css = xml([...bookRels.values()].find((r) => r.type.endsWith("/styles"))?.path);
  const codes = new Map(kids(kid(css, "numFmts"), "numFmt").map((n) => [n.attrs.numFmtId!, n.attrs.formatCode ?? ""]));
  const formats = kids(kid(css, "cellXfs"), "xf").map((x) => codes.get(x.attrs.numFmtId ?? "") ?? BUILTIN[x.attrs.numFmtId ?? ""] ?? "");
  const base = kid(book, "workbookPr")?.attrs.date1904 === "1" ? 1462 : 0;

  const all = kids(kid(book, "sheets"), "sheet");
  return {
    sheets: sheets.map((s): FormSheet => {
      const index = all.findIndex((n) => n.attrs.name === s.name);
      const path = bookRels.get(relId(all[index]!, "id"))!.path;
      const ws = xml(path)!;
      const formulas = new Map<string, string>();
      for (const c of deep(kid(ws, "sheetData"), "c")) {
        const f = kid(c, "f");
        if (f) formulas.set(key(c.attrs.r!), f.text);
        // 数で入っている日付を、画面で見える形にする
        const cell = s.cells.get(key(c.attrs.r!));
        const date = cell && (c.attrs.t ?? "n") === "n" && typeof cell.value === "string" && dateText(Number(cell.value) + base, formats[Number(c.attrs.s ?? 0)] ?? "");
        if (date) cell.value = date;
      }
      const title = names.find((n) => n.attrs.name === "_xlnm.Print_Titles" && Number(n.attrs.localSheetId) === index)?.text ?? "";
      const own = rels(path);
      const drawing = kid(ws, "drawing");
      const dpath = drawing && own.get(relId(drawing, "id"))?.path;
      const dnode = xml(dpath);
      return {
        ...s, formulas, hidden: (all[index]!.attrs.state ?? "visible") !== "visible",
        titleRows: Number(/\$(\d+):\$(\d+)$/.exec(title)?.[2] ?? 0),
        shapes: dnode ? readShapes(dnode, s, scheme) : [],
        lost: {
          charts: [...deep(dnode, "graphicFrame")].length,
          images: [...deep(dnode, "pic")].length - s.pictures.length,
          validations: kid(ws, "dataValidations") !== undefined, conditional: kids(ws, "conditionalFormatting").length > 0,
          comments: [...own.values()].some((r) => r.type.endsWith("/comments")),
        },
      };
    }),
  };
}

const BUILTIN: Record<string, string> = { 14: "yyyy/m/d", 15: "yyyy/m/d", 22: "yyyy/m/d", 30: "yyyy/m/d", 31: 'yyyy"年"m"月"d"日"', 58: 'm"月"d"日"' };

/** 日付の書式なら、その形の文字にする。日付でなければ undefined */
export function dateText(serial: number, format: string): string | undefined {
  const code = format.split(";")[0]!.replace(/\[[^\]]*\]/g, "").replace(/\\(.)/g, '"$1"');
  const letters = code.replace(/"[^"]*"/g, "").toLowerCase();
  if (!(serial >= 1 && serial < 2958466) || !/[yg]/.test(letters) || !/[md]/.test(letters)) return undefined;
  const d = new Date(Math.round((serial - 25569) * 86400000));
  const [y, m, day] = [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()];
  if (/g/.test(letters)) return `${y}年${m}月${day}日`; // 和暦は扱わない
  return code.replace(/"([^"]*)"|(y+)|(m+)|(d+)|[@hs]|AM\/PM/gi, (_, text?: string, yy?: string, mm?: string, dd?: string) =>
    text ?? (yy ? (yy.length > 2 ? String(y) : String(y % 100).padStart(2, "0")) : mm ? String(m).padStart(Math.min(mm.length, 2), "0") : dd ? String(day).padStart(Math.min(dd.length, 2), "0") : ""));
}

function key(ref: string): string {
  const [, letters, digits] = /^([A-Z]+)(\d+)$/.exec(ref)!;
  return `${Number(digits) - 1},${[...letters!].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1}`;
}

// ---- 図形

interface Box { x: number; y: number; width: number; height: number }

function readShapes(root: Node, s: TemplateSheet, scheme: Node | undefined): Shape[] {
  const xs = starts(s.colPx), ys = starts(s.rowPx);
  // 読み取った範囲より外にはみ出した分は、最後のセルと同じ大きさが続くとみなす
  const place = (pos: number[], px: number[], i: number) => pos[i] ?? pos.at(-1)! + (i - px.length) * (px.at(-1) ?? 20);
  const point = (n: Node | undefined) => {
    const v = (tag: string) => Number(kid(n, tag)?.text ?? 0);
    return { x: place(xs, s.colPx, v("col")) + v("colOff") / EMU, y: place(ys, s.rowPx, v("row")) + v("rowOff") / EMU };
  };
  const out: Shape[] = [];
  for (const anchor of root.kids) {
    let frame: Box;
    if (anchor.tag === "absoluteAnchor") {
      const p = kid(anchor, "pos")!.attrs, e = kid(anchor, "ext")!.attrs;
      frame = { x: Number(p.x) / EMU, y: Number(p.y) / EMU, width: Number(e.cx) / EMU, height: Number(e.cy) / EMU };
    } else {
      const a = point(kid(anchor, "from"));
      const to = kid(anchor, "to"), ext = kid(anchor, "ext")?.attrs;
      const b = to ? point(to) : { x: a.x + Number(ext?.cx ?? 0) / EMU, y: a.y + Number(ext?.cy ?? 0) / EMU };
      frame = { x: a.x, y: a.y, width: b.x - a.x, height: b.y - a.y };
    }
    for (const n of anchor.kids) walk(n, frame, out, scheme);
  }
  return out;
}

/** グループの中の図形は、グループの中だけの座標で書かれているので、外の座標に直しながらたどる */
function walk(n: Node, frame: Box, out: Shape[], scheme: Node | undefined): void {
  if (n.tag === "sp" || n.tag === "cxnSp") { const s = shape(n, frame, scheme); if (s) out.push(s); return; }
  if (n.tag !== "grpSp") return;
  const x = kid(n, "grpSpPr", "xfrm");
  const [off, size] = [kid(x, "chOff")?.attrs, kid(x, "chExt")?.attrs];
  for (const c of n.kids) {
    const inner = c.tag === "grpSp" ? kid(c, "grpSpPr", "xfrm") : kid(c, "spPr", "xfrm");
    const [o, e] = [kid(inner, "off")?.attrs, kid(inner, "ext")?.attrs];
    if (!off || !size || !o || !e) continue;
    const kx = frame.width / (Number(size.cx) || 1), ky = frame.height / (Number(size.cy) || 1);
    walk(c, {
      x: frame.x + (Number(o.x) - Number(off.x)) * kx, y: frame.y + (Number(o.y) - Number(off.y)) * ky,
      width: Number(e.cx) * kx, height: Number(e.cy) * ky,
    }, out, scheme);
  }
}

function colorOf(fill: Node | undefined, scheme: Node | undefined): string | undefined {
  const c = fill?.kids[0];
  if (!c) return undefined;
  if (c.tag === "srgbClr") return c.attrs.val!.toUpperCase();
  if (c.tag === "sysClr") return (c.attrs.lastClr ?? "000000").toUpperCase();
  if (c.tag !== "schemeClr") return undefined;
  const alias: Record<string, string> = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };
  const base = kid(scheme, alias[c.attrs.val!] ?? c.attrs.val!)?.kids[0];
  return (base?.attrs.lastClr ?? base?.attrs.val)?.toUpperCase();
}

function shape(n: Node, frame: Box, scheme: Node | undefined): Shape | undefined {
  const pr = kid(n, "spPr");
  const ln = kid(pr, "ln");
  const kind = kid(pr, "prstGeom")?.attrs.prst ?? "";
  const styled = colorOf(kid(n, "style", "lnRef"), scheme);
  const lineColor = kid(ln, "noFill") ? undefined : colorOf(kid(ln, "solidFill"), scheme) ?? (Number(kid(n, "style", "lnRef")?.attrs.idx ?? 0) > 0 ? styled : undefined);
  const paragraphs = kids(kid(n, "txBody"), "p");
  const runs = paragraphs.flatMap((p) => p.kids.filter((k) => k.tag === "r" || k.tag === "fld"));
  const text = paragraphs.map((p) => p.kids.map((k) => (k.tag === "br" ? "\n" : kid(k, "t")?.text ?? "")).join("")).join("\n").replace(/\s+$/, "");
  // 書式は、いちばん長い文字のものを代表にする
  const main = runs.toSorted((a, b) => (kid(b, "t")?.text.length ?? 0) - (kid(a, "t")?.text.length ?? 0))[0];
  const r = kid(main, "rPr");
  const face = [kid(r, "ea")?.attrs.typeface, kid(r, "latin")?.attrs.typeface].find((f) => f && !f.startsWith("+"));
  const owner = paragraphs.find((p) => main && p.kids.includes(main));
  const algn = kid(owner, "pPr")?.attrs.algn;
  const anchor = kid(n, "txBody", "bodyPr")?.attrs.anchor;
  const fill = kid(pr, "noFill") ? undefined : colorOf(kid(pr, "solidFill"), scheme);
  if (frame.width < 2 && frame.height < 2) return undefined;
  return {
    ...frame, text,
    font: {
      name: face, size: Number(r?.attrs.sz ?? 1100) / 100, bold: r?.attrs.b === "1", italic: r?.attrs.i === "1",
      color: colorOf(kid(r, "solidFill"), scheme) ?? colorOf(kid(n, "style", "fontRef"), scheme) ?? "000000",
    },
    h: algn === "ctr" ? "center" : algn === "r" ? "right" : "left", v: anchor === "ctr" ? "center" : anchor === "b" ? "bottom" : "top",
    line: lineColor && { color: lineColor, width: Number(ln?.attrs.w ?? 9525) / 12700 }, fill: fill === "FFFFFF" ? undefined : fill,
    plain: n.tag === "sp" && (kind === "rect" || kind === "roundRect" || kind === "") && (text !== "" || lineColor !== undefined || fill !== undefined),
  } as Shape;
}
