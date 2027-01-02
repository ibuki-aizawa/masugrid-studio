// partsOf が分けたパーツを、直しやすい形にまとめる。同じ間隔で並ぶものは「繰り返し」、全面の塗りは「背景」、細かい塗りの集まりは「マス目ペイント」にする。
import type { Border, Edge } from "../masugrid/src/xlsx.ts";
import { expand, packed, type Dab, type Part, type TextPart } from "./parts.ts";
import { starts, sum, type FormSheet } from "./read.ts";

const key = (v: unknown) => JSON.stringify(v);
const bare = (p: Part): p is TextPart => p.kind === "text" && !p.text && !p.label && !p.repeat && !p.paint;
const sides = (b: Border) => (["left", "top", "right", "bottom"] as const).filter((d) => b[d]);
const nextOf = (t: string, i: number) => (/^\d+$/.test(t) ? String(Number(t) + i) : /^[A-Z]$/.test(t) ? String.fromCharCode(t.charCodeAt(0) + i) : t);

export function tidy(parts: Part[], s: FormSheet, rows: number): Part[] {
  const w = sum(s.colPx), ys = starts(s.rowPx), h = ys[rows]!, xs = starts(s.colPx);
  let list = [...parts];
  // 白い紙の上の、白い塗り
  const filled = (p: Part): p is TextPart => bare(p) && p.fill !== null && !sides(p.border).length;
  if (!s.gridlines && !list.some((p) => filled(p) && p.fill !== "FFFFFF" && p.width >= w && p.height >= h)) list = list.filter((p) => !(filled(p) && p.fill === "FFFFFF"));
  for (const p of list) if (filled(p) && p.x <= 0 && p.y <= 0 && p.width >= w && p.height >= h) p.back = true;
  list = fills(list, s, xs, ys, rows, filled);
  list = lines(list, xs, ys, rows);
  list = repeats(list);
  const rank = (p: Part) => (p.kind !== "text" ? 4 : p.back ? 0 : p.text ? 3 : p.fill && !p.paint ? 1 : p.paint ? 2 : 2.5);
  return list.map((p, i) => ({ p, i })).sort((a, b) => rank(a.p) - rank(b.p) || a.i - b.i).map(({ p }) => p);
}

/** 塗り。ほかの色に隠れているだけの所をつないで帯に戻し、残った細かいものは、ペイントにまとめる */
function fills(list: Part[], s: FormSheet, xs: number[], ys: number[], rows: number, filled: (p: Part) => p is TextPart): Part[] {
  const mine = list.filter((p): p is TextPart => filled(p) && !p.back), color = new Map<string, string>(), cols = s.colPx.length;
  const cellsOf = (p: { x: number; y: number; width: number; height: number }, go: (k: string) => void) => { for (let r = 0; r < rows; r++) if (ys[r]! >= p.y && ys[r]! < p.y + p.height) for (let c = 0; c < cols; c++) if (xs[c]! >= p.x && xs[c]! < p.x + p.width) go(`${r},${c}`); };
  for (const p of mine) cellsOf(p, (k) => color.set(k, p.fill!));
  const count = new Map<string, number>();
  for (const v of color.values()) count.set(v, (count.get(v) ?? 0) + 1);
  const done = new Set<string>(), out: TextPart[] = [];
  for (const [fill] of [...count].sort((a, b) => b[1] - a[1])) {
    const own = mine.filter((p) => p.fill === fill);
    done.add(fill);
    if (own.length < 4) { out.push(...own); continue; }
    const open = (k: string) => color.has(k) && !done.has(color.get(k)!) || color.get(k) === fill;
    const spans = Array.from({ length: rows }, (_, r) => {
      const at = Array.from({ length: cols }, (_, c) => c).filter((c) => color.get(`${r},${c}`) === fill);
      if (!at.length) return undefined;
      const [a, b] = [at[0]!, at.at(-1)!];
      return Array.from({ length: b - a + 1 }, (_, i) => `${r},${a + i}`).every(open) ? { a, b } : null;
    });
    const wide = spans.reduce<{ a: number; b: number } | undefined>((m, v) => (v && (!m || v.b - v.a > m.b - m.a) ? v : m), undefined);
    const rects: TextPart[] = [];
    let good = Boolean(wide);
    for (let r = 0; r < rows && good; r++) {
      const v = spans[r];
      if (v === undefined) continue;
      if (v === null) { good = false; break; }
      if (!Array.from({ length: wide!.b - wide!.a + 1 }, (_, i) => `${r},${wide!.a + i}`).every(open)) { good = false; break; }
      const last = rects.at(-1);
      if (last && last.y + last.height === ys[r]) last.height += s.rowPx[r]!;
      else rects.push({ ...own[0]!, x: xs[wide!.a]!, y: ys[r]!, width: xs[wide!.b + 1]! - xs[wide!.a]!, height: s.rowPx[r]!, id: own[rects.length]?.id ?? `${own[0]!.id}-${r}` });
    }
    if (good && rects.length < own.length) { out.push(...rects); continue; }
    const dabs: Dab[] = [];
    for (const [k, v] of color) if (v === fill) { const [r, c] = k.split(",").map(Number) as [number, number]; dabs.push({ x: xs[c]!, y: ys[r]!, w: s.colPx[c]!, h: s.rowPx[r]!, color: fill }); }
    out.push({ ...own[0]!, fill: null, ...packed(dabs) });
  }
  return [...out, ...list.filter((p) => !(filled(p) && !p.back))];
}

/** 線。文字のセルやほかの線で途切れている所をつないで、同じ長さにそろうものだけ、そろえる */
function lines(list: Part[], xs: number[], ys: number[], rows: number): Part[] {
  const rule = (p: Part): p is TextPart => bare(p) && !p.fill && sides(p.border).length === 1;
  const words = list.filter((p) => p.kind === "text" && p.text), gone = new Set<Part>(), made: TextPart[] = [];
  const groups = new Map<string, TextPart[]>();
  for (const p of list) if (rule(p) && sides(p.border)[0] === "left") { const k = key([p.border.left]); groups.set(k, [...(groups.get(k) ?? []), p]); }
  for (const all of groups.values()) {
    const left = new Set(all);
    for (const span of [...new Map(all.map((p) => [key([p.y, p.height]), { y: p.y, height: p.height }])).values()].sort((a, b) => b.height - a.height)) {
      const at = [...left].filter((p) => p.y >= span.y && p.y + p.height <= span.y + span.height && ys.slice(0, rows).filter((y) => y >= span.y && y < span.y + span.height && !(y >= p.y && y < p.y + p.height))
        .every((y) => words.some((t) => p.x >= t.x && p.x <= t.x + t.width && y >= t.y && y < t.y + t.height)));
      for (const p of at) { left.delete(p); gone.add(p); made.push({ ...p, y: span.y, height: span.height }); }
    }
  }
  return [...list.filter((p) => !gone.has(p)), ...made];
}

/** 同じ見た目で、同じ間隔に3つ以上並ぶもの */
function repeats(list: Part[]): Part[] {
  const out = [...list];
  for (const way of ["x", "y"] as const) {
    const across = way === "x" ? "y" : "x", groups = new Map<string, TextPart[]>();
    for (const p of out) {
      if (p.kind !== "text" || p.back || p.paint || p.repeat || p.label || /\{\{/.test(p.text)) continue;
      const serial = /^(\d+|[A-Z])$/.test(p.text), k = key([p[across], p.width, p.height, p.fill, serial ? "#" : p.text, p.font, p.h, p.v, p.rotation, serial ? 0 : p.border]);
      groups.set(k, [...(groups.get(k) ?? []), p]);
    }
    for (const all of groups.values()) {
      all.sort((a, b) => a[way] - b[way]);
      for (let i = 0; i < all.length - 2;) {
        const gap = all[i + 1]![way] - all[i]![way];
        let n = 2;
        while (all[i + n] && all[i + n]![way] - all[i + n - 1]![way] === gap) n++;
        const run = all.slice(i, i + n), [a, z, mid] = [run[0]!, run.at(-1)!, run[1]!];
        const serial = run.every((p, j) => p.text === nextOf(a.text, j)) && a.text !== mid.text;
        // 両端の、外側の線だけが違うのはかまわない
        const even = run.slice(1, -1).every((p) => key(p.border) === key(mid.border)) && (serial || run.every((p) => p.text === a.text));
        const size = way === "x" ? "width" : "height", first = way === "x" ? "left" : "top", last = way === "x" ? "right" : "bottom";
        const ends = key({ ...mid.border, [first]: undefined }) === key({ ...a.border, [first]: undefined }) && key({ ...mid.border, [last]: undefined }) === key({ ...z.border, [last]: undefined });
        if (n < 3 || !even || !ends) { i++; continue; }
        const outer = key(a.border) !== key(mid.border) || key(z.border) !== key(mid.border) ? { [first]: a.border[first] ?? null, [last]: z.border[last] ?? null } : undefined;
        const p: TextPart = { ...a, border: mid.border, [size]: z[way] + z[size] - a[way], repeat: { w: a.width, h: a.height, dx: way === "x" ? gap : a.width, dy: way === "y" ? gap : a.height, ...(serial && { serial }), ...(outer && { outer }) } };
        out.splice(out.indexOf(a), 1, p);
        for (const q of run.slice(1)) out.splice(out.indexOf(q), 1);
        i += n;
      }
    }
  }
  return out;
}
export type { Edge };
