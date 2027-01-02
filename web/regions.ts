// できた Excel の中から、見出し、表、本文の文字の場所を見つける。キャンバスで押して見た目を直したり、原稿の行と行き来したりできるようにする。
import type { TemplateSheet } from "../masugrid/src/index.ts";
import { chapters, kinds, plain } from "../src/manuscript.ts";
import type { Box } from "../src/parts.ts";
import { at, cellText, starts } from "../src/read.ts";

export type Zone = "h1" | "h2" | "h3" | "table" | "body";
export interface Region {
  what: Zone; box: Box; text: string;
  /** 原稿の行(0 始まり)。line から end の手前までが、この場所のもと */
  line: number; end: number;
  /** 中の行。y は、シートの上からの px */
  rows: { y: number; height: number; text: string }[];
}

/** 本文のシートを順に見る。skips は、シートごとの、各ページの上の枠の行数 */
export function regions(sheets: TemplateSheet[], md: string, skips: number[]): Region[][] {
  const { marks } = chapters(md), left = marks.filter((m) => m.kind === "heading"), tables = marks.filter((m) => m.kind === "table");
  const last = md.split("\n").length;
  let here = 0;
  const all = sheets.map((s, n) => {
    const skip = skips[n] ?? 0;
    const xs = starts(s.colPx), ys = starts(s.rowPx), merges = new Map(s.merges.map((m) => [`${m.row},${m.col}`, m]));
    const covered = new Set<string>();
    for (const m of s.merges) for (let y = 0; y < m.rows; y++) for (let x = 0; x < m.cols; x++) if (x || y) covered.add(`${m.row + y},${m.col + x}`);
    const rows = new Map<number, { col: number; rows: number; cols: number; text: string; boxed: boolean }[]>();
    for (const [k, c] of s.cells) {
      const [row, col] = at(k), b = c.style.border;
      if (row < skip || covered.has(k)) continue;
      const { rows: r, cols } = merges.get(k) ?? { rows: 1, cols: 1 }, text = cellText(c.value), boxed = Boolean(b?.top && b.bottom);
      if (!text.trim() && !boxed) continue;
      const list = rows.get(row);
      if (list) list.push({ col, rows: r, cols, text, boxed }); else rows.set(row, [{ col, rows: r, cols, text, boxed }]);
    }
    const out: { what: Zone; text: string; line: number; from: number; to: number; l: number; r: number; rows: { from: number; to: number; text: string }[] }[] = [];
    for (const row of [...rows.keys()].sort((a, b) => a - b)) {
      const cells = rows.get(row)!.sort((a, b) => a.col - b.col), texts = cells.filter((c) => c.text.trim());
      const l = Math.min(...cells.map((c) => c.col)), r = Math.max(...cells.map((c) => c.col + c.cols)), to = row + Math.max(...cells.map((c) => c.rows));
      const near = out.at(-1), said = plain(texts.map((c) => c.text).join(""));
      const next = left[0], head = next && texts.length <= 2 && said.endsWith(next.text) && said.length - next.text.length < 12;
      let what: Zone = "body";
      if (head) { left.shift(); here = next.line; what = next.level > 3 ? "body" : (`h${next.level}` as Zone); }
      else if (cells.filter((c) => c.boxed).length > 1 || (near?.what === "table" && row < near.to)) what = "table";
      const line = { from: row, to, text: said };
      // 続いている表や文字は、1つにまとめる
      if (near && near.what === what && !head && row <= near.to + (what === "table" ? 0 : 1)) { Object.assign(near, { to: Math.max(near.to, to), l: Math.min(near.l, l), r: Math.max(near.r, r) }); near.rows.push(line); }
      else {
        let from = head ? here : here + 1;
        if (what === "table") { const i = tables.findIndex((t) => t.line > here); if (i >= 0 && tables[i]!.line < (left[0]?.line ?? last)) { from = here = tables[i]!.line; tables.splice(0, i + 1); } }
        out.push({ what, line: from, from: row, to, l, r, text: texts[0]?.text ?? "", rows: [line] });
      }
    }
    return out.map(({ what, text, line, from, to, l, r, rows }): Region => ({
      what, text, line, end: last, rows: rows.map((x) => ({ y: ys[x.from]!, height: ys[Math.min(x.to, ys.length - 1)]! - ys[x.from]!, text: x.text })),
      box: { x: xs[l]!, y: ys[from]!, width: xs[Math.min(r, xs.length - 1)]! - xs[l]!, height: ys[Math.min(to, ys.length - 1)]! - ys[from]! },
    }));
  });
  const flat = all.flat();
  flat.forEach((z, i) => { z.end = Math.max(z.line + 1, flat[i + 1]?.line ?? last); });
  return all;
}

const bare = (line: string) => plain(line.replace(/^\s*(?:[-*+]|\d+[.)]|>|#{1,6})\s+/, "").replace(/<br\s*\/?>/gi, "")).replace(/\|/g, "");
/** キャンバスで押した所の、原稿の行。text は、押したセルの行の文字 */
export function lineOf(md: string, z: Region, text: string): number {
  if (/^h\d$/.test(z.what) || !text) return z.line;
  const lines = md.split("\n"), kind = kinds(lines);
  let found = -1, most = 0;
  for (let i = z.line; i < Math.min(z.end, lines.length); i++) {
    const a = bare(lines[i]!);
    if (!a || kind[i] === "front") continue;
    // 長い段落はセルの中で折り返しても1つのまま。表の行は、セルの文字をつなげたものと同じになる
    const same = text.includes(a) ? a.length : a.includes(text) ? text.length : 0;
    if (same > most) { most = same; found = i; }
  }
  return found < 0 ? z.line : found;
}
/** 原稿の行が、できあがりのどこにあたるか。zones は、本文のシートを通した並び */
export function placeOf(md: string, zones: readonly Region[], line: number): { zone: number; row?: number } | undefined {
  let zone = -1;
  zones.forEach((z, i) => { if (z.line <= line && (zone < 0 || z.line >= zones[zone]!.line)) zone = i; });
  if (zone < 0) return undefined;
  if (zones[zone]!.line === line && /^h\d$/.test(zones[zone]!.what)) return { zone };
  const a = bare(md.split("\n")[line] ?? "");
  if (!a) return { zone };
  // 表のあとの段落は、次の見出しまでの間のどこかにある
  const from = zones.findLastIndex((z, i) => i <= zone && z.line <= line && /^h\d$/.test(z.what)), stop = zones.findIndex((z, i) => i > zone && z.line > line);
  let best: { zone: number; row: number } | undefined, most = 0;
  for (let i = Math.max(0, from); i < (stop < 0 ? zones.length : stop); i++) zones[i]!.rows.forEach((r, row) => {
    const same = !r.text ? 0 : r.text === a ? a.length * 2 : r.text.includes(a) ? a.length : a.includes(r.text) ? r.text.length : 0;
    if (same > most) { most = same; best = { zone: i, row }; }
  });
  return best ?? { zone };
}
