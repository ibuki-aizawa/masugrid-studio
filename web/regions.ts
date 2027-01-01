// できた Excel の中から、見出し、表、本文の文字の場所を見つける。キャンバスで押して、見た目を直せるようにする。
import type { TemplateSheet } from "../masugrid/src/index.ts";
import type { Box } from "../src/parts.ts";
import { at, cellText, starts } from "../src/read.ts";

export type Zone = "h1" | "h2" | "h3" | "table" | "body";
export interface Region { what: Zone; box: Box; text: string }

const plain = (s: string) => s.normalize("NFKC").replace(/\[([^\]]*)\]\([^)]*\)/g, "$1").replace(/[\s*_`~#\\]/g, "");
/** 原稿の見出しを、深さと文字で順に取り出す */
export function headings(md: string): { level: number; text: string }[] {
  let fence = "";
  return md.replace(/^---\r?\n[^]*?\r?\n---\r?\n/, "").split(/\r?\n/).flatMap((line) => {
    const mark = /^ {0,3}(```+|~~~+)/.exec(line)?.[1];
    if (mark && (!fence || mark.startsWith(fence))) { fence = fence ? "" : mark; return []; }
    const m = fence ? null : /^ {0,3}(#{1,6})\s+(.+?)\s*#*\s*$/.exec(line);
    return m ? [{ level: m[1]!.length, text: plain(m[2]!) }] : [];
  });
}

/** 本文のシートを順に見る。skip は、毎ページの枠の行数 */
export function regions(sheets: TemplateSheet[], md: string, skip: number): Region[][] {
  const left = headings(md);
  return sheets.map((s) => {
    const xs = starts(s.colPx), ys = starts(s.rowPx), merges = new Map(s.merges.map((m) => [`${m.row},${m.col}`, m]));
    const covered = new Set<string>();
    for (const m of s.merges) for (let y = 0; y < m.rows; y++) for (let x = 0; x < m.cols; x++) if (x || y) covered.add(`${m.row + y},${m.col + x}`);
    const rows = new Map<number, { col: number; rows: number; cols: number; text: string; boxed: boolean }[]>();
    for (const [k, c] of s.cells) {
      const [row, col] = at(k), b = c.style.border;
      if (row < skip || covered.has(k)) continue;
      const { rows: r, cols } = merges.get(k) ?? { rows: 1, cols: 1 }, text = cellText(c.value), boxed = Boolean(b?.top && b.bottom);
      if (text.trim() || boxed) rows.set(row, [...(rows.get(row) ?? []), { col, rows: r, cols, text, boxed }]);
    }
    const out: (Region & { from: number; to: number; l: number; r: number })[] = [];
    for (const row of [...rows.keys()].sort((a, b) => a - b)) {
      const cells = rows.get(row)!.sort((a, b) => a.col - b.col), texts = cells.filter((c) => c.text.trim());
      const l = Math.min(...cells.map((c) => c.col)), r = Math.max(...cells.map((c) => c.col + c.cols)), to = row + Math.max(...cells.map((c) => c.rows));
      const near = out.at(-1), said = plain(texts.map((c) => c.text).join(""));
      const next = left[0], head = next && texts.length <= 2 && said.endsWith(next.text) && said.length - next.text.length < 12;
      let what: Zone = "body";
      if (head) { left.shift(); what = next.level > 3 ? "body" : (`h${next.level}` as Zone); }
      else if (cells.filter((c) => c.boxed).length > 1 || (near?.what === "table" && row < near.to)) what = "table";
      // 続いている表や文字は、1つにまとめる
      if (near && near.what === what && !head && row <= near.to + (what === "table" ? 0 : 1)) Object.assign(near, { to: Math.max(near.to, to), l: Math.min(near.l, l), r: Math.max(near.r, r) });
      else out.push({ what, from: row, to, l, r, text: texts[0]?.text ?? "", box: { x: 0, y: 0, width: 0, height: 0 } });
    }
    return out.map(({ what, text, from, to, l, r }) => ({ what, text, box: { x: xs[l]!, y: ys[from]!, width: xs[Math.min(r, xs.length - 1)]! - xs[l]!, height: ys[Math.min(to, ys.length - 1)]! - ys[from]! } }));
  });
}
