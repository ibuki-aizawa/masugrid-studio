// エクスポートしたテーマの zip(theme.yaml、template.xlsx、sample.md)を、続きを直せる形に戻す。
// 新規作成したテーマは、雛形のセルからパーツを組み立て直す。同じ雛形にならなければ、様式をインポートしたときと同じ形で開く。
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { parse } from "yaml";
import { SpecError } from "../masugrid/src/index.ts";
import { coerce, resolveTheme } from "../masugrid/src/theme.ts";
import type { Border, Edge, Font } from "../masugrid/src/xlsx.ts";
import { bandOf, type Band, type Bar } from "./bands.ts";
import { build, isMap, TEMPLATE, type Json } from "./build.ts";
import { fromFile, type Draft } from "./draft.ts";
import { blocks, rowsIn, type Plan } from "./guess.ts";
import { exampleOf, used } from "./keys.ts";
import { front } from "./manuscript.ts";
import { areaOf, partId, type Part, type StampPart, type TextPart } from "./parts.ts";
import { cellText, readForm, sidesOf, starts, sum, type Form, type FormSheet, type Range } from "./read.ts";
import { tidy } from "./tidy.ts";
import { keepYaml } from "./yaml.ts";
import { blankForm, lookOf, mainColor, recolor, scratch, turn, type Orientation, type Start } from "./scratch.ts";

const CELL = 20;
const inTheme = (name: string) => /^(?:[^/]+\/)?theme\.yaml$/.test(name) && !name.startsWith("__MACOSX/");

/** Studio で保存した zip を開く。ドラフトか、エクスポートしたテーマかは、中身で見分ける */
export async function openZip(data: Uint8Array, begins: Start[]): Promise<Draft> {
  return isTheme(data) ? fromTheme(data, begins) : fromFile(data);
}
/** エクスポートしたテーマの zip か。ドラフトなら false */
export function isTheme(data: Uint8Array): boolean {
  const names: string[] = [];
  try { unzipSync(data, { filter: (f) => { names.push(f.name); return false; } }); } catch { throw new SpecError("zip を読み込めません"); }
  return names.some(inTheme) && !names.some((n) => /^(?:[^/]+\/)?draft\.json$/.test(n));
}

/** ギャラリーなどのテーマを出発点にする。雛形があれば、表紙と枠も引き継ぐ。side は用紙の向きで、省くとテーマのまま */
export async function startFrom(start: Start, begins: Start[], side?: Orientation): Promise<{ form: Form; plan: Plan }> {
  if (!start.template) return scratch(start, side);
  let { form, plan } = await fromTheme(zipSync({ "theme.yaml": strToU8(start.yaml!), [TEMPLATE]: start.template }), begins);
  plan.name = `${start.name} をもとにしたテーマ`;
  if (side && plan.base && form.sheets[0]!.orientation !== side) form = turn(form, plan, side);
  return { form, plan };
}

export async function fromTheme(data: Uint8Array, begins: Start[]): Promise<Draft> {
  let zip: Record<string, Uint8Array>, own: Json;
  try { zip = unzipSync(data); } catch { throw new SpecError("zip を読み込めません"); }
  const main = Object.keys(zip).find(inTheme);
  if (!main) throw new SpecError("theme.yaml が入っていません");
  try { own = coerce(parse(strFromU8(zip[main]!), { schema: "failsafe" })) as Json; } catch { throw new SpecError("theme.yaml を読み込めません"); }
  if (!isMap(own)) throw new SpecError("theme.yaml を読み込めません");
  const dir = main.slice(0, -"theme.yaml".length), file = zip[dir + String(own.excelTemplate ?? TEMPLATE)];
  if (!file) throw new SpecError(`表紙と枠の入った ${TEMPLATE} がありません`);
  const theme = await resolveTheme(own, async () => { throw new SpecError("ほかのファイルを使うテーマは開けません"); });

  const book = readForm(file), look = lookOf(theme), name = theme.name.trim() || "新しいテーマ";
  const { name: _, excelTemplate: __, header: ___, footer: ____, revisions, ...rest } = own;
  const bands = bandsIn(rest, own.cover, book);
  if (isMap(revisions)) Object.assign(look.history, { columns: theme.revisions.columns, rows: theme.revisions.rows });
  const plan = ((): Plan => {
    const cover = theme.sheets.cover ? book.sheets.findIndex((s) => s.name === theme.labels.cover) : -1;
    const body = book.sheets.findIndex((s) => [...s.cells.values()].some((c) => cellText(c.value).trim() === "{{body}}") && !Object.values(bands ?? {}).some((b) => b.sheet !== undefined && book.sheets[b.sheet] === s));
    if (body < 0) return { name, cover, body, frame: 0, left: 1, right: 1, texts: {}, samples: {}, look, parts: [], gone: [], area: {} };
    const s = book.sheets[body]!, { range } = blocks(s).find((b) => b.text.trim() === "{{body}}")!;
    return { name, cover, body, frame: range.row, left: range.col, right: s.colPx.length - range.col - range.cols, texts: {}, samples: {}, look, parts: [], gone: [], area: {} };
  })();

  if (bands) plan.bands = bands;

  const sample = zip[`${dir}sample.md`] && strFromU8(zip[`${dir}sample.md`]!);
  plan.samples = samplesOf(sample);
  let draft: Omit<Draft, "own" | "source"> | undefined;
  if (isMap(own.header) && isMap(own.page)) {
    const made = await rebuilt(book, { ...plan, bars: { header: { ...theme.header }, footer: { ...theme.footer } } }, rest, theme.page.orientation, begins);
    if (same(book, readForm(build(made.form, made.plan).template))) draft = { ...made, manual: {}, step: "cover", sheet: 0 };
  }
  draft ??= { form: roomy(book, plan), plan: { ...plan, more: { ...rest, ...(own.header ? { header: own.header } : {}), ...(own.footer ? { footer: own.footer } : {}) } }, manual: {}, step: "cover", sheet: Math.max(0, plan.cover, plan.cover < 0 ? plan.body : 0) };
  if (draft.plan.more) draft = { ...draft, ...(await unfolded(draft.form, draft.plan)) };
  const text = strFromU8(zip[main]!);
  if (text !== build(draft.form, draft.plan).theme) await keepYaml(draft.form, draft.plan, text, own); // 手で直した書き方やコメントを残す
  return {
    ...draft, source: `エクスポートしたテーマ「${name}」を開きました`,
    own: sample === undefined || sample === build(draft.form, draft.plan).sample ? undefined : sample,
  };
}

/** セクションごとのヘッダーフッター。theme.yaml の設定から取り出し、もとの設定からは外す */
export function bandsIn(rest: Json, cover: unknown, book: Form): Plan["bands"] {
  const out: Record<string, Band> = {}, blank = { left: "", center: "", right: "" };
  const bar = (v: unknown): Bar => ({ ...blank, ...(isMap(v) && v) });
  const mode = (header: unknown, footer: unknown) => (isMap(header) || isMap(footer) ? "own" : header === false && footer === false ? "none" : "default");
  if (isMap(cover) && (cover.header !== undefined || cover.footer !== undefined)) {
    const m = mode(cover.header, cover.footer);
    out.cover = { mode: m, ...(m === "own" && { bars: { header: bar(cover.header), footer: bar(cover.footer) } }) };
  }
  if (!isMap(rest.sections)) return Object.keys(out).length ? out : undefined;
  const sections: Json = {};
  for (const [name, v] of Object.entries(rest.sections)) {
    if (!isMap(v)) { sections[name] = v; continue; }
    const { header, footer, frame, ...look } = v, at = typeof frame === "string" ? book.sheets.findIndex((s) => s.name === frame) : -1;
    sections[name] = look;
    if (header === undefined && footer === undefined && frame === undefined) continue;
    const m = at >= 0 ? "own" : mode(header, footer), s = book.sheets[at];
    out[name] = { mode: m, ...(m === "own" && { bars: { header: bar(header), footer: bar(footer) } }), ...(s && { sheet: at, frame: bodyAt(s)?.range.row ?? 0 }) };
  }
  rest.sections = sections;
  return Object.keys(out).length ? out : undefined;
}
const bodyAt = (s: FormSheet) => blocks(s).find((b) => b.text.trim() === "{{body}}");

/** サンプル原稿の front matter から、変数の値を取り出す */
function samplesOf(text: string | undefined): Record<string, string> {
  return Object.fromEntries(Object.entries(front(text ?? "")?.fields ?? {}).filter(([k, v]) => v !== "" && v !== exampleOf(k)));
}

/** 雛形の本文は3行しかないので、様式として読み直せるように行を足し、{{body}} を除く */
function roomy(form: Form, plan: Plan): Form {
  return { sheets: form.sheets.map((s, i) => (i === plan.body || bandOf(plan, i) !== undefined ? room(s, rowsIn(form, plan, i)) : s)) };
}
function room(s: FormSheet, frame: number): FormSheet {
  const more = 8, cells: FormSheet["cells"] = new Map();
  for (const [k, c] of s.cells) {
    const [row, col] = k.split(",").map(Number) as [number, number];
    if (row < frame) cells.set(k, c);
    else if (row === s.rowPx.length - 1) cells.set(`${row + more},${col}`, { style: c.style });
    else if (row === frame + 1) for (let r = frame; r < s.rowPx.length - 1 + more; r++) cells.set(`${r},${col}`, { style: c.style });
  }
  const rowPx = [...s.rowPx, ...Array.from({ length: more }, () => s.rowPx.at(-1)!)];
  return { ...s, cells, rowPx, merges: s.merges.filter((m) => m.row < frame) };
}

// ---- はじめから作ったテーマ

async function rebuilt(book: Form, plan: Plan, rest: Json, orientation: Orientation, begins: Start[]): Promise<{ form: Form; plan: Plan }> {
  const cover = book.sheets[plan.cover], body = book.sheets[plan.body];
  const form = blankForm(orientation, (cover ?? body ?? book.sheets[0]!).gridlines);
  const made: Plan = { ...plan, cover: cover ? 0 : -1, body: body ? 1 : -1, parts: [], ...(plan.bands && { bands: structuredClone(plan.bands) }) };
  const sided = (s: FormSheet, sheet: number, frame: number) => { const x = sidesOf(room(s, frame), frame); if (x.left || x.right || x.bottom) (made.sides ??= {})[sheet] = x; };
  for (const b of Object.values(made.bands ?? {})) { // セクションだけの枠
    const own = book.sheets[b.sheet ?? -1];
    if (!own) continue;
    b.sheet = form.sheets.length;
    form.sheets.push({ ...structuredClone(form.sheets[1]!), name: own.name });
    made.parts.push(...partsOf(own, b.sheet, b.frame!, plan.look.font));
    sided(own, b.sheet, b.frame!);
  }
  if (cover) {
    const area = { rows: Math.round(sum(cover.rowPx) / CELL), cols: Math.round(sum(cover.colPx) / CELL) }, usual = areaOf(form, made, 0);
    if (area.rows !== usual.rows || area.cols !== usual.cols) made.area = { 0: area };
    made.parts.push(...partsOf(cover, 0, cover.rowPx.length, plan.look.font));
  }
  if (body) { made.parts.push(...partsOf(body, 1, plan.frame, plan.look.font)); sided(body, 1, plan.frame); }
  made.base = { ...rest, cover: await coverLike(made, orientation, begins, String(rest.extends ?? "standard")), page: { ...(rest.page as Json), orientation, columns: null } };
  return { form, plan: made };
}

/** 表紙の組み方は、theme.yaml には書かれていない。ギャラリーに投稿するときに要るので、置き方のいちばん近い出発点のものを使う */
async function coverLike(plan: Plan, orientation: Orientation, begins: Start[], parent: string): Promise<Json> {
  const spot = (p: Part) => JSON.stringify([p.kind, p.x, p.y, p.width, p.height, p.kind === "text" ? p.text : ""]);
  const own = new Set(plan.parts.filter((p) => p.sheet === 0).map(spot));
  let best: { rate: number; plan: Plan } | undefined;
  for (const b of begins) {
    const { plan: p } = await scratch(b, orientation), rate = p.parts.filter((x) => own.has(spot(x))).length / p.parts.length;
    if (rate >= 0.5 && rate > (best?.rate ?? 0)) best = { rate, plan: p };
  }
  if (best) { recolor(best.plan, mainColor(plan)); return best.plan.base!.cover as Json; }
  const { cover } = await resolveTheme(parent, async () => { throw new SpecError("ほかのファイルを使うテーマは開けません"); });
  return { ...cover, lineColor: mainColor(plan), fill: mainColor(plan) };
}

type Side = "left" | "top" | "right" | "bottom";
const SIDES: Side[] = ["left", "top", "right", "bottom"];
/** セルの境目に引かれた線。"h,行,列" は、その行の上の境目。"v,行,列" は、その列の左の境目 */
function linesOf(s: FormSheet, rows: number): Map<string, Edge> {
  const out = new Map<string, Edge>(), cols = s.colPx.length, at = (r: number, c: number) => s.cells.get(`${r},${c}`)?.style.border;
  for (let r = 0; r <= rows; r++) for (let c = 0; c <= cols; c++) {
    const h = c < cols ? (r < rows ? at(r, c)?.top : undefined) ?? at(r - 1, c)?.bottom : undefined, v = r < rows ? (c < cols ? at(r, c)?.left : undefined) ?? at(r, c - 1)?.right : undefined;
    if (h) out.set(`h,${r},${c}`, h);
    if (v) out.set(`v,${r},${c}`, v);
  }
  return out;
}
const sideKeys = (r: Range, side: Side): string[] => (side === "top" || side === "bottom"
  ? Array.from({ length: r.cols }, (_, i) => `h,${side === "top" ? r.row : r.row + r.rows},${r.col + i}`)
  : Array.from({ length: r.rows }, (_, i) => `v,${r.row + i},${side === "left" ? r.col : r.col + r.cols}`));
const eq = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
const cellsIn = (r: Range): string[] => Array.from({ length: r.rows * r.cols }, (_, i) => `${r.row + Math.floor(i / r.cols)},${r.col + (i % r.cols)}`);

/** 雛形のシートの、上から rows 行までを、パーツに分ける */
export function partsOf(s: FormSheet, sheet: number, rows: number, face: string): Part[] {
  const xs = starts(s.colPx), ys = starts(s.rowPx), cols = s.colPx.length, lines = linesOf(s, rows);
  const box = (r: Range) => ({ x: xs[r.col]!, y: ys[r.row]!, width: xs[r.col + r.cols]! - xs[r.col]!, height: ys[r.row + r.rows]! - ys[r.row]! });
  const fillAt = (k: string) => s.cells.get(k)?.style.fill;
  const edge = (keys: string[]): Edge | undefined => { const e = lines.get(keys[0]!); return e && keys.every((k) => eq(lines.get(k), e)) ? e : undefined; };
  const boxed = (r: Range): Edge | undefined => { const e = edge(sideKeys(r, "left")); return e && SIDES.every((d) => eq(edge(sideKeys(r, d)), e)) ? e : undefined; };
  const font = (f: Font | undefined): Font => Object.fromEntries(Object.entries(f ?? {}).filter(([k, v]) => v && !(k === "name" && v === face))) as Font; // 本文と同じ書体は、あとで本文の書体を変えたときに付いてくるようにする
  const base = (r: Range) => ({ id: partId(), sheet, ...box(r) });
  let texts = blocks(s, rows).filter((b) => b.text).map(({ range, text }) => ({ range, text, style: s.cells.get(`${range.row},${range.col}`)!.style, fill: null as string | null, border: {} as Border }));
  const busy = new Set(texts.flatMap((t) => cellsIn(t.range))), done = new Set<string>();
  type Text = (typeof texts)[number];

  // 押印欄。見出しのセルの下に、空いた四角が続くもの
  const stamps: { heads: Text[]; end: number; dated: boolean; edge: Edge }[] = [], taken = new Set<Text>();
  const column = (t: Text): { end: number; dated?: Text; edge: Edge } | undefined => {
    const e = boxed(t.range), { row, col, rows: high, cols: wide } = t.range;
    if (!e || t.style.h !== "center" || box(t.range).height !== CELL || used(t.text).length) return undefined;
    for (let end = row + high + 1; end <= rows; end++) {
      const room = { row: row + high, col, rows: end - row - high, cols: wide };
      if (cellsIn({ ...room, row: end - 1, rows: 1 }).some((k) => busy.has(k) || fillAt(k))) return undefined;
      if (!edge(sideKeys(room, "bottom"))) continue;
      if (room.rows < 2 || !eq(boxed(room), e)) return undefined;
      const dated = texts.find((d) => eq([d.range.row, d.range.col, d.range.cols], [end, col, wide]) && /^[\s　]*年[\s　]*月[\s　]*日$/.test(d.text) && eq(boxed(d.range), e));
      return { end: dated ? dated.range.row + dated.range.rows : end, dated, edge: e };
    }
    return undefined;
  };
  for (const t of texts) {
    const c = taken.has(t) ? undefined : column(t);
    if (!c) continue;
    const before = stamps.find(({ heads: h, end, dated, edge: e }) => { const p = h.at(-1)!; return eq([end, dated, e, p.range.row, p.range.col + p.range.cols, p.style.fill, font(p.style.font)], [c.end, Boolean(c.dated), c.edge, t.range.row, t.range.col, t.style.fill, font(t.style.font)]); });
    if (before) before.heads.push(t); else stamps.push({ heads: [t], end: c.end, dated: Boolean(c.dated), edge: c.edge });
    taken.add(t); if (c.dated) taken.add(c.dated);
  }
  texts = texts.filter((t) => !taken.has(t));
  const seals = stamps.map(({ heads, end, dated, edge: e }): StampPart => {
    const { row, col } = heads[0]!.range, last = heads.at(-1)!.range, r = { row, col, rows: end - row, cols: last.col + last.cols - col };
    for (const k of cellsIn(r)) done.add(k);
    for (const d of SIDES) for (const k of sideKeys(r, d)) lines.delete(k);
    for (const k of [...lines.keys()]) { const [, y, x] = k.split(",").map(Number) as [number, number, number]; if (y >= row && y < end && x >= col && x < col + r.cols) lines.delete(k); }
    return { ...base(r), kind: "stamps", names: heads.map((h) => h.text), dated, font: font(heads[0]!.style.font), fill: heads[0]!.style.fill ?? null, edge: e };
  });

  // 塗り。文字のセルだけが塗られていれば文字の塗り、広がっていれば下に敷いた四角とみなす
  const under: { r: Range; fill: string | null; border: Border }[] = [];
  const owner = new Map(texts.flatMap((t) => cellsIn(t.range).map((k) => [k, t] as const)));
  const byColor = new Map<string, Set<string>>();
  for (const k of cellsIn({ row: 0, col: 0, rows, cols })) { const f = fillAt(k); if (f && !done.has(k)) byColor.set(f, (byColor.get(f) ?? new Set()).add(k)); }
  for (const [fill, set] of byColor) for (const r of rects(set, (k) => fillAt(k) !== undefined)) {
    const mine = cellsIn(r).filter((k) => set.has(k));
    if (mine.every((k) => owner.has(k))) for (const k of mine) owner.get(k)!.fill = fill; else under.push({ r, fill, border: {} });
  }
  under.sort((a, b) => b.r.rows * b.r.cols - a.r.rows * a.r.cols);

  // 罫線。続いた線がぜんぶ文字のセルの辺なら文字の枠、そうでなければ四角か線のパーツとみなす
  const sides = new Set(texts.flatMap((t) => SIDES.filter((d) => edge(sideKeys(t.range, d))).flatMap((d) => sideKeys(t.range, d))));
  const runs = runsOf(lines), framing = new Set(runs.filter((r) => r.every((k) => sides.has(k))).flat());
  for (const t of texts) for (const d of SIDES) { const keys = sideKeys(t.range, d), e = edge(keys); if (e && keys.every((k) => framing.has(k))) t.border[d] = e; }
  for (const k of framing) lines.delete(k);
  for (const top of runsOf(lines).filter((r) => r[0]!.startsWith("h"))) {
    if (!top.every((k) => lines.has(k))) continue;
    const [, row, col] = top[0]!.split(",").map(Number) as [number, number, number];
    for (let end = rows; end > row; end--) {
      const r = { row, col, rows: end - row, cols: top.length }, e = boxed(r);
      if (!e) continue;
      const border = { left: e, top: e, right: e, bottom: e }, on = under.find((u) => eq(u.r, r));
      if (on) on.border = border; else under.push({ r, fill: null, border });
      for (const d of SIDES) for (const k of sideKeys(r, d)) lines.delete(k);
      break;
    }
  }
  for (const run of runsOf(lines)) {
    const [way, a, b] = run[0]!.split(","), row = Number(a), col = Number(b), e = lines.get(run[0]!)!;
    under.push(way === "h" ? { r: { row: Math.max(0, row - 1), col, rows: 1, cols: run.length }, fill: null, border: row ? { bottom: e } : { top: e } }
      : { r: { row, col: Math.min(col, cols - 1), rows: run.length, cols: 1 }, fill: null, border: col < cols ? { left: e } : { right: e } });
  }

  // 見出しのセルと値のセルが並んでいれば、1つのパーツにまとめる
  const text = ({ range, text: value, style, fill, border }: Text): TextPart => ({ ...base(range), kind: "text", text: value, font: font(style.font), h: !style.h || style.h === "general" ? "left" : style.h, v: style.v ?? "center", ...(style.rotation ? { rotation: style.rotation } : {}), ...(style.indent ? { indent: style.indent } : {}), fill, border });
  const gone = new Set<Text>(), words: Part[] = [];
  for (const t of texts) {
    if (gone.has(t)) continue;
    const { row, col, rows: high, cols: wide } = t.range;
    const value = used(t.text).length || t.style.v !== "center" || t.style.h !== (t.fill ? "center" : "left") || !Object.keys(t.border).length ? undefined
      : texts.find((v) => eq([v.range.row, v.range.col, v.range.rows], [row, col + wide, high]) && /^\{\{\s*[\w.-]+\s*\}\}$/.test(v.text) && SIDES.every((d) => eq(v.border[d], t.border[d])) && (t.fill || !v.fill));
    if (!value) { words.push(text(t)); continue; }
    gone.add(value);
    words.push({ ...text(value), ...box({ row, col, rows: high, cols: wide + value.range.cols }), label: { text: t.text, width: box(t.range).width, font: font(t.style.font), fill: t.fill } });
  }
  return [...under.map(({ r, fill, border }): TextPart => ({ ...base(r), kind: "text", text: "", font: {}, h: "left", v: "center", fill, border })), ...words, ...seals,
    ...s.pictures.filter((p) => p.row < rows).map((p): Part => ({ id: partId(), sheet, kind: "image", x: xs[p.col]! + p.offsetX, y: ys[p.row]! + (p.offsetY ?? 0), width: p.width, height: p.height, data: p.data, ext: p.ext, alt: p.alt }))];
}

/** 続いて引かれた、同じ線のまとまり */
function runsOf(lines: Map<string, Edge>): string[][] {
  const out: string[][] = [], seen = new Set<string>();
  const keys = [...lines.keys()].map((k) => { const [w, r, c] = k.split(","); return { k, w: w!, r: Number(r), c: Number(c) }; }).sort((a, b) => a.r - b.r || a.c - b.c);
  for (const { k, w, r, c } of keys) {
    if (seen.has(k)) continue;
    const run: string[] = [];
    for (let i = 0, at = k; lines.has(at) && eq(lines.get(at), lines.get(k)); i++, at = w === "h" ? `h,${r},${c + i}` : `v,${r + i},${c}`) { run.push(at); seen.add(at); }
    out.push(run);
  }
  return out;
}

/** 同じ色のセルを、四角に分ける。欠けているところがほかの色の下に隠れているだけなら、1つの四角にする */
function rects(set: Set<string>, filled: (k: string) => boolean): Range[] {
  const whole = (keys: string[]): Range => {
    const at = keys.map((k) => k.split(",").map(Number) as [number, number]), r = at.map(([v]) => v), c = at.map(([, v]) => v);
    return { row: Math.min(...r), col: Math.min(...c), rows: Math.max(...r) - Math.min(...r) + 1, cols: Math.max(...c) - Math.min(...c) + 1 };
  };
  const all = whole([...set]);
  if (cellsIn(all).every(filled)) return [all];
  const out: Range[] = [], left = new Set(set);
  while (left.size) {
    const group: string[] = [], next = [left.values().next().value!];
    left.delete(next[0]!);
    while (next.length) {
      const k = next.pop()!, [r, c] = k.split(",").map(Number) as [number, number];
      group.push(k);
      for (const n of [`${r - 1},${c}`, `${r + 1},${c}`, `${r},${c - 1}`, `${r},${c + 1}`]) if (left.delete(n)) next.push(n);
    }
    const box = whole(group);
    if (cellsIn(box).every(filled)) { out.push(box); continue; }
    const rest = new Set(group);
    for (const k of group.sort((a, b) => { const [p, q] = [a, b].map((v) => v.split(",").map(Number) as [number, number]) as [[number, number], [number, number]]; return p[0] - q[0] || p[1] - q[1]; })) {
      if (!rest.has(k)) continue;
      const [row, col] = k.split(",").map(Number) as [number, number], r = { row, col, rows: 1, cols: 1 };
      while (rest.has(`${row},${col + r.cols}`)) r.cols++;
      while (cellsIn({ ...r, row: row + r.rows, rows: 1 }).every((n) => rest.has(n))) r.rows++;
      for (const n of cellsIn(r)) rest.delete(n);
      out.push(r);
    }
  }
  return out;
}

/** 表紙と枠のセルを、全部パーツに置き換える。同じ見た目にならなければ、様式のまま開く */
async function unfolded(form: Form, plan: Plan): Promise<{ form: Form; plan: Plan }> {
  const sheets = [...form.sheets], parts: Part[] = [];
  const open = (i: number, rows: number) => {
    const s = form.sheets[i];
    if (!s) return;
    parts.push(...tidy(partsOf(s, i, rows, plan.look.font), s, rows));
    sheets[i] = { ...s, cells: new Map([...s.cells].filter(([k]) => Number(k.split(",")[0]) >= rows)), merges: s.merges.filter((m) => m.row >= rows), pictures: s.pictures.filter((p) => p.row >= rows) };
  };
  if (plan.cover >= 0) open(plan.cover, form.sheets[plan.cover]!.rowPx.length);
  if (plan.body >= 0) open(plan.body, plan.frame);
  const next = { form: { sheets }, plan: { ...plan, parts: [...plan.parts, ...parts] } };
  try { if (looksSame(readForm(build(form, plan).template), readForm(build(next.form, next.plan).template))) return next; } catch { /* 様式のまま開く */ }
  return { form, plan };
}
/** 空の結合と、白い塗りの違いは見た目に出ないので、数えない */
function looksSame(a: Form, b: Form): boolean {
  const plain = (f: Form): Form => ({ sheets: f.sheets.map((s) => ({ ...s,
    merges: s.merges.filter((m) => cellText(s.cells.get(`${m.row},${m.col}`)?.value)),
    cells: new Map([...s.cells].map(([k, c]) => [k, c.style.fill === "FFFFFF" && !s.gridlines ? { ...c, style: { ...c.style, fill: undefined } } : c])) })) });
  return same(plain(a), plain(b));
}

/** 2つの雛形が、Excel で見て同じか */
export function same(a: Form, b: Form): boolean {
  const view = (f: Form) => f.sheets.map((s) => ({
    size: [s.name, s.colPx, s.rowPx, s.orientation, s.paper, s.margins, s.gridlines, s.header, s.footer],
    lines: [...linesOf(s, s.rowPx.length)].map(([k, e]) => `${k} ${e.line} ${e.color}`).sort(),
    cells: [...s.cells].flatMap(([k, c]) => { const text = cellText(c.value); return text ? [[k, text, c.style.font, c.style.h, c.style.v, c.style.rotation, c.style.fill]] : c.style.fill ? [[k, c.style.fill]] : []; }).sort((x, y) => (x[0]! < y[0]! ? -1 : 1)),
    merges: s.merges.map((m) => `${m.row},${m.col},${m.rows},${m.cols}`).sort(),
    pictures: s.pictures.map((p) => [p.col, p.row, p.offsetX, p.offsetY, p.width, p.height, p.alt, p.data.length]),
  }));
  return eq(view(a), view(b));
}
/** 原稿と画像をまとめた zip の中身。テーマでもドラフトでもなく、.md があるときだけ返す */
export function documentIn(data: Uint8Array): { name: string; data: Uint8Array }[] | undefined {
  const names: string[] = [];
  let size = 0;
  try { unzipSync(data, { filter: (f) => { names.push(f.name); size += f.originalSize; return false; } }); } catch { return undefined; }
  if (size > 100_000_000 || names.length > 1000 || names.some((n) => /(?:^|\/)(?:theme\.ya?ml|draft\.json)$/.test(n)) || !names.some((n) => /\.(?:md|markdown)$/i.test(n))) return undefined;
  return Object.entries(unzipSync(data, { filter: (f) => !/(?:^|\/)(?:\.|__MACOSX\/)|\/$/.test(f.name) })).map(([name, data]) => ({ name: name.replace(/^.*\//, ""), data }));
}
