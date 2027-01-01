// 見出し、表、改訂履歴の見た目を、様式の中の実例から読み取る。
import type { Cell, Line } from "../masugrid/src/xlsx.ts";
import { blocks, isHistory, isToc } from "./guess.ts";
import { normalize } from "./keys.ts";
import { cellText, edges, gridColumns, starts, type Form, type FormSheet, type Range } from "./read.ts";

export interface HeadingLook {
  size: number; bold: boolean; color: string; fill: string | null; line: Line | null; lineColor: string; rows: number; barColor: string | null; indent: number;
}
export interface TableLook { headFill: string | null; headColor: string; headBold: boolean; headAlign: "center" | "column"; line: Line; lineColor: string; sides: boolean }
export interface Column { label: string; field: string; width: number | null; align: "left" | "center" | "right" }
export interface Look {
  font: string; size: number; color: string;
  headings: [HeadingLook, HeadingLook, HeadingLook];
  /** 見出しと表の実例を様式の中で見つけたか。見つからないものは、本文に合わせた控えめな形にしてある */
  found: { h1: boolean; h2: boolean; h3: boolean; table: boolean; history: boolean };
  titles: { size: number; color: string; align: "left" | "center" };
  table: TableLook;
  history: { use: boolean; label: string; columns: Column[] | null; rows: number };
  toc: { use: boolean; label: string };
}

const plainHeading = (size: number, bold: boolean): HeadingLook => ({ size, bold, color: "000000", fill: null, line: null, lineColor: "000000", rows: 1, barColor: null, indent: 0 });
const mostly = <T>(list: T[]): T | undefined => {
  const n = new Map<string, { v: T; n: number }>();
  for (const v of list) { const k = JSON.stringify(v); const e = n.get(k) ?? { v, n: 0 }; e.n++; n.set(k, e); }
  return [...n.values()].sort((a, b) => b.n - a.n)[0]?.v;
};

export function guessLook(form: Form, cover: number, body: number, frame: number): Look {
  const pages = form.sheets.filter((s, i) => i !== cover && !s.hidden);
  const main = body < 0 ? pages : [form.sheets[body]!, ...pages.filter((s) => s !== form.sheets[body])];
  const plain = pages.filter((s) => !isToc(s) && !isHistory(s));

  // 本文の文字。使われている文字の数がいちばん多い書式
  const sizes = new Map<string, number>();
  for (const s of pages) for (const b of blocks(s)) {
    const f = s.cells.get(`${b.range.row},${b.range.col}`)!.style.font;
    if (b.text && f?.name && b.text !== "{{body}}") { const k = JSON.stringify([f.name, f.size]); sizes.set(k, (sizes.get(k) ?? 0) + b.text.length * (b.range.row < frame ? 0.2 : 1)); }
  }
  const [font, raw] = JSON.parse([...sizes].sort((a, b) => b[1] - a[1])[0]?.[0] ?? '["ＭＳ ゴシック",10]') as [string, number];
  const size = Math.min(14, Math.max(8, raw));

  const examples: [HeadingLook[], HeadingLook[], HeadingLook[]] = [[], [], []];
  let base: number | undefined;
  for (const s of main.filter((x) => plain.includes(x))) for (const b of blocks(s)) {
    if (b.range.row < frame) continue;
    const d = depthOf(b.text);
    if (!d) continue;
    const x = starts(s.colPx)[b.range.col]!;
    if (d === 1) base ??= x;
    examples[d - 1]!.push({ ...headingLook(s, b.range), indent: Math.min(5, Math.max(0, Math.round((x - (base ?? x)) / 10))) });
  }
  const headings = examples.map((e, i) => mostly(e) ?? plainHeading(size, i === 0)) as Look["headings"];

  const history = pages.find(isHistory);
  const toc = pages.find(isToc);
  // 列の幅は、できあがりの方眼のセル数で持つ。履歴のシートと本文のシートで幅が違えば、割合を合わせる
  const wide = (s: FormSheet) => s.colPx.reduce((a, b) => a + b, 0);
  const cellPx = history && body >= 0 ? wide(history) / gridColumns(form.sheets[body]!) : 20;
  const columns = history && historyColumns(history, frame, cellPx);
  const titled = [history, toc].filter((s) => s !== undefined).flatMap((s) => blocks(s).filter((b) => /(改訂|変更|改定|更新)履歴|目次/.test(b.text.replace(/\s/g, "")) && b.text.length < 24).map((b) => ({ s, b })))[0];
  const tableAt = plain.map((s) => ({ s, head: tableHead(s, frame) })).find((x) => x.head) ?? (history && { s: history, head: tableHead(history, frame) });
  return {
    font, size, color: "000000", headings,
    found: { h1: examples[0].length > 0, h2: examples[1].length > 0, h3: examples[2].length > 0, table: Boolean(tableAt?.head), history: Boolean(columns) },
    titles: titled ? titleLook(titled.s, titled.b.range) : { size: Math.max(size, 14), color: "000000", align: "center" },
    table: tableAt?.head ? tableLook(tableAt.s, tableAt.head) : { headFill: "D9D9D9", headColor: "000000", headBold: false, headAlign: "center", line: "thin", lineColor: "000000", sides: true },
    history: { use: Boolean(history), label: history ? history.name : "改訂履歴", columns: columns?.columns ?? null, rows: columns?.rows ?? 0 },
    toc: { use: Boolean(toc), label: toc?.name ?? "目次" },
  };
}

function depthOf(text: string): 1 | 2 | 3 | undefined {
  const t = text.normalize("NFKC").trim();
  if (t.length > 60 || t.includes("\n")) return undefined;
  if (/^\d+([.-]\d+){2}[.]?\s*[^\d\s.]/.test(t)) return 3;
  if (/^\d+[.-]\d+[.]?\s*[^\d\s.%]/.test(t)) return 2;
  return /^(\d+[.](?!\d)\s*\D|第\d+章|■)/.test(t) ? 1 : undefined;
}

const cell = (s: FormSheet, row: number, col: number): Cell | undefined => s.cells.get(`${row},${col}`);

/** その場所のセルを、見出しのサンプルとして読む */
export function headingLook(s: FormSheet, r: Range): HeadingLook {
  const a = cell(s, r.row, r.col)?.style;
  const last = cell(s, r.row + r.rows - 1, r.col)?.style.border?.bottom;
  const left = a?.border?.left;
  return {
    size: Math.min(40, Math.max(6, a?.font?.size ?? 10)), bold: Boolean(a?.font?.bold), color: a?.font?.color ?? "000000", fill: a?.fill ?? null,
    line: last?.line ?? null, lineColor: last?.color ?? "000000", rows: Math.min(5, r.rows),
    barColor: left && (left.line === "thick" || left.line === "medium") ? left.color : null, indent: 0,
  };
}
function titleLook(s: FormSheet, r: Range): Look["titles"] {
  const a = cell(s, r.row, r.col)?.style;
  const xs = starts(s.colPx);
  const middle = (xs[r.col]! + xs[r.col + r.cols]!) / 2 / xs.at(-1)!;
  return { size: a?.font?.size ?? 14, color: a?.font?.color ?? "000000", align: a?.h === "center" || (middle > 0.35 && middle < 0.65) ? "center" : "left" };
}

/** 罫線で囲まれた文字のセルが3つ以上並ぶ、いちばん上の行。塗りのあるものを先に選ぶ */
function tableHead(s: FormSheet, frame: number): Range[] | undefined {
  const heads = tableRows(s, frame);
  return heads.find((r) => cell(s, r[0]!.row, r[0]!.col)?.style.fill) ?? heads[0];
}
function tableRows(s: FormSheet, frame: number): Range[][] {
  const rows = new Map<number, Range[]>();
  for (const b of blocks(s)) {
    if (b.range.row < frame || !b.text.trim()) continue;
    const e = edges(s, b.range);
    if (e.top && e.bottom) rows.set(b.range.row, [...(rows.get(b.range.row) ?? []), b.range]);
  }
  return [...rows.values()].filter((r) => r.length >= 3);
}
/** 選んだセルを含む、罫線のある行。見つからなければ、そのセルだけ */
export function rowAt(s: FormSheet, r: Range): Range[] {
  return tableRows(s, 0).find((row) => row.some((x) => x.row === r.row && x.col === r.col)) ?? [r];
}
/** その場所のセルの並びを、表の見出しのサンプルとして読む */
export function tableLook(s: FormSheet, head: Range[]): TableLook {
  const a = cell(s, head[0]!.row, head[0]!.col)?.style;
  const all = head.map((r) => edges(s, r));
  const line = mostly(all.flatMap((e) => [e.top, e.bottom, e.left, e.right].filter((x) => x !== undefined)));
  const center = head.filter((r) => cell(s, r.row, r.col)?.style.h === "center").length;
  return {
    headFill: a?.fill ?? null, headColor: a?.font?.color ?? "000000", headBold: Boolean(a?.font?.bold), headAlign: center * 2 >= head.length ? "center" : "column",
    line: line?.line ?? "thin", lineColor: line?.color ?? "000000", sides: all.some((e) => e.left || e.right),
  };
}

const FIELDS: [RegExp, string][] = [
  [/^(NO|項番|番号|#|通番)$/, "no"], [/^(版|版数|バージョン|VER|REV|改訂番号|VERSION)$/, "version"], [/日付?$/, "date"], [/区分|種別|分類/, "kind"],
  [/箇所|項目|項番|ページ|頁|シート|対象/, "place"], [/内容|概要|記事|摘要/, "description"], [/理由|事由|備考/, "reason"], [/承認/, "approver"], [/確認|審査|査閲|検印/, "reviewer"], [/担当|作成|変更者|改訂者|更新者|氏名|記入/, "author"],
];

function historyColumns(s: FormSheet, frame: number, cellPx: number): { columns: Column[]; rows: number } | undefined {
  // 枠の行と取り違えないように、履歴らしい見出しがいちばん多い行を選ぶ
  const hits = (r: Range[]) => r.filter((x) => FIELDS.some(([re]) => re.test(normalize(cellText(cell(s, x.row, x.col)?.value))))).length;
  const head = tableRows(s, frame).filter((r) => hits(r) >= 2).sort((a, b) => hits(b) - hits(a))[0];
  if (!head) return undefined;
  const xs = starts(s.colPx);
  const taken = new Set<string>();
  const columns = head.map((r, i): Column => {
    const text = cellText(cell(s, r.row, r.col)?.value).trim();
    let field = FIELDS.find(([re, f]) => !taken.has(f) && re.test(normalize(text)))?.[1] ?? `column${i + 1}`;
    if (taken.has(field)) field = `column${i + 1}`;
    taken.add(field);
    const under = cell(s, r.row + r.rows, r.col)?.style;
    return {
      label: text, field, width: Math.max(1, Math.round((xs[r.col + r.cols]! - xs[r.col]!) / cellPx)),
      align: under?.h === "center" ? "center" : under?.h === "right" ? "right" : "left",
    };
  });
  // 見出しの下に、罫線のある行がいくつ続くか
  let rows = 0;
  for (let row = head[0]!.row + head[0]!.rows; row < s.rowPx.length && cell(s, row, head[0]!.col)?.style.border?.bottom; row++) rows++;
  return { columns, rows: Math.min(200, rows) };
}
