// 様式のどのシートが表紙でどこが枠か、どのセルに何を差し込むかを、最初に見当を付ける。
// 当たらないこともあるので、結果はすべて画面から直せる形(Plan)にする。
import type { Band, Bars } from "./bands.ts";
import type { SectionLook } from "./sections.ts";
import { at, cellText, edges, isWatermark, starts, type Form, type FormSheet, type Range, type Sides } from "./read.ts";
import { keyOf, normalize, used } from "./keys.ts";
import type { Part } from "./parts.ts";
import { guessLook, type Look } from "./style.ts";

/** テーマ一式を作るための決めごと。画面で直せるのは、この中身だけ */
/** 元の様式を持っていて、比べたりスタイルを写したりできるか */
/** もとにした設定。画面で直さないところは、ここから出す */
export const givenOf = (plan: Plan): Record<string, unknown> | undefined => plan.base ?? plan.more ?? plan.given;
export const hasOriginal = (plan: Plan): boolean => !plan.base && !plan.more;
export interface Plan {
  name: string;
  /** 表紙と枠にするシートの番号。使わなければ -1 */
  cover: number; body: number;
  /** 毎ページの上に繰り返す行の数 */
  frame: number;
  /** 本文を置く左端の列と、右端に空ける列の数 */
  left: number; right: number;
  /** セルやテキストボックスに入れる文字。itemId から引く。元の文字のままなら載せない */
  texts: Record<string, string>;
  /** サンプル原稿に入れる値。様式に書かれていた文字を使う */
  samples: Record<string, string>;
  look: Look;
  /** 名前付きセクションの見た目。なければ、もとにしたテーマのまま */
  sections?: Record<string, SectionLook>;
  /** 画面で足したパーツと、様式から動かしたパーツ。あとのものほど上に重なる */
  parts: Part[];
  /** 消したか、パーツにして動かした、様式のセルや図形の itemId */
  gone: string[];
  /** 表紙の印刷範囲。シートの番号から引く。なければ、紙1ページ分 */
  area: Record<number, { rows: number; cols: number }>;
  /** もとにしたテーマの設定。画面で直さないところは、このままエクスポートする */
  base?: Record<string, unknown>;
  /** 様式をインポートしてエクスポートしたテーマを開き直したときの、もとの設定。このときは、元の様式を持っていない */
  more?: Record<string, unknown>;
  /** 様式をインポートしたテーマで、YAML に書き足した設定 */
  given?: Record<string, unknown>;
  /** YAML の欄か、開いたテーマの書き方。data は、この文字と同じ意味になる設定。画面で変えたところだけを、この文字に書き込む。follows は、省いてあるので見出し1と同じになる、ページの題の項目 */
  yaml?: { text: string; data: Record<string, unknown>; follows?: ("size" | "color")[] };
  /** ページの上と下に印刷する文字。様式をインポートしたときは、様式のものを使う */
  bars?: Bars;
  /** 本文を囲む線。枠のシートの番号から引く。なければ、そのシートに引いてある線 */
  sides?: Record<number, Sides>;
  /** セクションごとのヘッダーフッター。載っていなければ、デフォルトを継承する。表紙は付けない */
  bands?: Record<string, Band>;
}
/** そのシートで、画面で直せる行の数。表紙は全部、枠は枠の行まで */
export function rowsIn(form: Form, plan: Pick<Plan, "cover" | "body" | "frame" | "bands">, sheet: number): number {
  return sheet === plan.cover ? form.sheets[sheet]!.rowPx.length : sheet === plan.body ? plan.frame : Object.values(plan.bands ?? {}).find((b) => b.sheet === sheet)?.frame ?? 0;
}

/** 文字を差し込めるもの。セル(結合を含む)か、テキストボックス */
export interface Item { id: string; sheet: number; text: string; formula?: string; range?: Range; shape?: number; picture?: number; empty: boolean }
export const itemId = (sheet: number, what: Range | number) => (typeof what === "number" ? `${sheet}/box${what}` : `${sheet}/${what.row},${what.col}`);

/** 結合をまとめたセルを、上の行から順に並べる */
export function blocks(s: FormSheet, rows = s.rowPx.length): { range: Range; text: string; formula?: string }[] {
  const merged = new Map(s.merges.map((m) => [`${m.row},${m.col}`, m]));
  const covered = new Set<string>();
  for (const m of s.merges) for (let y = 0; y < m.rows; y++) for (let x = 0; x < m.cols; x++) if (x || y) covered.add(`${m.row + y},${m.col + x}`);
  return [...s.cells].filter(([k]) => !covered.has(k) && at(k)[0] < rows).map(([k, c]) => {
    const [row, col] = at(k);
    return { range: merged.get(k) ?? { row, col, rows: 1, cols: 1 }, text: cellText(c.value), formula: s.formulas.get(k) };
  }).sort((a, b) => a.range.row - b.range.row || a.range.col - b.range.col);
}

/** 画面で選べるもの。空のセルは、結合されているか罫線で囲まれているものだけ */
export function items(form: Form, plan: Pick<Plan, "cover" | "body" | "frame" | "gone" | "bands">, sheet: number): Item[] {
  const s = form.sheets[sheet];
  const rows = s && rowsIn(form, plan, sheet);
  if (!s || !rows) return [];
  const bottom = starts(s.rowPx)[rows]!;
  return [
    ...blocks(s, rows).filter((b) => b.text || b.formula !== undefined || b.range.cols > 1 || boxed(s, b.range))
      .map((b): Item => ({ id: itemId(sheet, b.range), sheet, text: b.text, formula: b.formula, range: b.range, empty: !b.text && b.formula === undefined })),
    ...s.shapes.flatMap((x, i): Item[] => (x.plain && x.text && !isWatermark(x) && x.y < bottom ? [{ id: itemId(sheet, i), sheet, text: x.text, shape: i, empty: false }] : [])),
    ...s.pictures.flatMap((p, i): Item[] => (p.row < rows ? [{ id: `${sheet}/pic${i}`, sheet, text: "", picture: i, empty: false }] : [])),
  ].filter((i) => !plan.gone.includes(i.id));
}
function boxed(s: FormSheet, r: Range): boolean {
  const e = edges(s, r);
  return Boolean(e.left && e.top && e.right && e.bottom);
}

export function guess(form: Form, name: string): Plan {
  const cover = guessCover(form);
  const { body, frame } = guessBody(form, cover);
  const plan: Plan = { name, cover, body, frame, left: 1, right: 1, texts: {}, samples: {}, look: guessLook(form, cover, body, frame), parts: [], gone: [], area: {} };
  if (body >= 0) plan.left = guessLeft(form.sheets[body]!, frame);
  guessTexts(form, plan);
  return plan;
}

// ---- 役割

const usable = (s: FormSheet) => !s.hidden && s.colPx.length > 1 && (s.cells.size > 0 || s.shapes.length > 0);
export const isHistory = (s: FormSheet) => /(改訂|変更|改定|更新)履歴/.test(s.name);
export const isToc = (s: FormSheet) => /目次/.test(s.name);

function guessCover(form: Form): number {
  const named = form.sheets.findIndex((s) => usable(s) && /表紙|cover|タイトル/i.test(s.name));
  if (named >= 0) return named;
  // 名前で分からなければ、先頭のシートに大きな文字があるかで決める
  const first = form.sheets.findIndex(usable);
  const s = form.sheets[first];
  if (!s || form.sheets.filter(usable).length < 2) return -1;
  const big = Math.max(0, ...[...s.cells.values()].filter((c) => cellText(c.value)).map((c) => c.style?.font?.size ?? 0), ...s.shapes.filter((x) => x.text && !isWatermark(x)).map((x) => x.font.size ?? 0));
  return big >= 16 && blocks(s).filter((b) => b.text).length < 30 ? first : -1;
}

/** 行の並びを比較するための文字列。数式の結果はシートごとに違うので、数式があることだけを使う */
function signature(s: FormSheet, row: number): string {
  const parts: string[] = [String(s.rowPx[row])];
  for (let c = 0; c < s.colPx.length; c++) {
    const cell = s.cells.get(`${row},${c}`);
    const text = s.formulas.has(`${row},${c}`) || (cell && c > 0 && keyOf(cellText(cell.value)) === undefined) ? "" : cellText(cell?.value).trim();
    const b = cell?.style.border;
    if (text || cell?.style.fill || b?.left || b?.top || b?.bottom || b?.right) parts.push(`${c}:${text}:${cell?.style.fill ?? ""}:${[b?.left, b?.top, b?.right, b?.bottom].map((e) => (e ? 1 : 0)).join("")}`);
  }
  return parts.join("|");
}
const blank = (s: FormSheet, row: number) => !signature(s, row).includes("|") && row < s.rowPx.length;

function guessBody(form: Form, cover: number): { body: number; frame: number } {
  const pages = form.sheets.map((s, i) => ({ s, i })).filter(({ s, i }) => i !== cover && usable(s));
  if (!pages.length) return { body: -1, frame: 0 };
  // すでに Masugrid の雛形なら、書かれている場所に従う
  for (const { s, i } of pages) {
    const mark = [...s.cells].find(([, c]) => cellText(c.value).trim() === "{{body}}")?.[0];
    if (mark) return { body: i, frame: at(mark)[0] };
  }
  // 2枚以上のシートで、上から同じ行が続く数を数える。いちばん多くのシートに共通する枠を選ぶ
  let best = { score: 0, body: -1, frame: 0 };
  for (const p of pages) {
    const same = pages.filter((q) => q !== p).map((q) => common(p.s, q.s)).filter((n) => n > 0).sort((a, b) => a - b);
    if (!same.length) continue;
    const frame = same[Math.floor((same.length - 1) / 2)]!; // 中央の値。目次どうしのように、枠より下まで同じシートに引きずられない
    const score = same.length * 10 + (/本文|本紙|様式|body/i.test(p.s.name) ? 5 : 0) + (new Set(p.s.colPx).size === 1 ? 3 : 0) - (isHistory(p.s) || isToc(p.s) ? 4 : 0);
    if (score > best.score) best = { score, body: p.i, frame };
  }
  if (best.body < 0) {
    const p = pages.find((q) => /本文|本紙|様式|body/i.test(q.s.name)) ?? pages.find((q) => !isHistory(q.s) && !isToc(q.s)) ?? pages[0]!;
    let first = 0;
    while (first < p.s.rowPx.length && blank(p.s, first)) first++;
    let end = first;
    while (end < p.s.rowPx.length && !blank(p.s, end)) end++;
    best = { score: 0, body: p.i, frame: p.s.titleRows || (end <= 12 && end < p.s.rowPx.length ? end : 0) };
  }
  const s = form.sheets[best.body]!;
  // 枠のすぐ下の空いた行は、枠と本文の間として残す
  if (best.frame && best.frame < s.titleRows && blank(s, best.frame)) best.frame++;
  else if (best.frame && !s.titleRows && blank(s, best.frame) && !blank(s, best.frame + 1)) best.frame++;
  return { body: best.body, frame: best.frame };
}

function common(a: FormSheet, b: FormSheet): number {
  let n = 0;
  const end = Math.min(a.rowPx.length, b.rowPx.length, 20);
  while (n < end && signature(a, n) === signature(b, n)) n++;
  // 結合の途中では切らない
  for (const m of a.merges) if (m.row < n && m.row + m.rows > n) n = m.row;
  while (n > 0 && blank(a, n - 1)) n--;
  return n;
}

export function guessLeft(s: FormSheet, frame: number): number {
  const cols = blocks(s).filter((b) => b.range.row >= frame && b.text.trim()).map((b) => b.range.col);
  return cols.length ? Math.min(5, Math.max(0, Math.min(...cols))) : 1;
}

// ---- 変数

/** 様式を見て、変数を plan.texts と plan.samples に入れる */
export function guessTexts(form: Form, plan: Plan): void {
  const set = (id: string, text: string, key: string, sample: string) => {
    plan.texts[id] = text;
    if (sample.trim() && !plan.samples[key]) plan.samples[key] = sample.trim();
  };
  // 表紙から順に決め、枠の数式が表紙のセルを指していれば、同じ項目にする
  for (const sheet of [plan.cover, plan.body]) {
    const s = form.sheets[sheet];
    if (!s) continue;
    const all = items(form, plan, sheet);
    const cells = all.filter((i) => i.range);
    const label = (i: Item) => (i.formula === undefined && i.text && !/^\s*[\[［<＜〔]/.test(i.text) ? keyOf(i.text) : undefined);
    const stamps = new Set(["approver", "reviewer"]);

    for (const item of all) {
      if (used(item.text).length || label(item)) continue;
      const own = inside(item.text);
      if (own) { for (const [key, sample] of own.keys) set(item.id, own.text, key, sample); continue; }
      if (item.formula !== undefined && /CELL\(\s*"filename"|SHEETNAME/i.test(item.formula)) { set(item.id, "{{sheet}}", "sheet", ""); continue; }
      const target = item.formula === undefined ? undefined : pointed(form, item.formula);
      if (target && plan.texts[target]) { plan.texts[item.id] = plan.texts[target]; continue; }
      if (!item.range) continue;

      // 左にある見出し。間に別のセルを挟むのは、日付と名前が並ぶ「作成」と「変更」だけ
      const r = item.range;
      const row = cells.filter((c) => c.range!.row <= r.row && c.range!.row + c.range!.rows > r.row && c.range!.col < r.col && (c.text || c.formula !== undefined || c.range!.cols > 1));
      const near = row.findLastIndex((c) => label(c) !== undefined);
      const between = near < 0 ? 0 : row.length - 1 - near;
      const word = near < 0 ? "" : normalize(row[near]!.text);
      if (near >= 0 && between <= 1) {
        const key = label(row[near]!)!;
        const pair = /^(作成|変更|更新|改訂)$/.test(word) && (between === 1 || cells.some((c) => c !== item && c.range!.row === r.row && c.range!.col === r.col + r.cols && !label(c)));
        if (pair) { const k = between === 0 ? (word === "作成" ? "date" : "updated") : key; set(item.id, `{{${k}}}`, k, item.text); continue; }
        if (between === 0 && !(item.empty && (stamps.has(key) || r.cols < 2))) { set(item.id, `{{${key}}}`, key, item.text); continue; }
      }
      // 上にある見出し。空のセルは押印欄のことが多いので、文字か数式があるときだけ
      const above = cells.find((c) => c.range!.col === r.col && c.range!.row + c.range!.rows === r.row && label(c));
      const heads = cells.filter((c) => c.range!.row === above?.range!.row && label(c)).length;
      if (above && !item.empty && (item.formula !== undefined || (heads > 1 && /\d/.test(item.text.normalize("NFKC"))))) { const key = label(above)!; set(item.id, `{{${key}}}`, key, item.text); continue; }
      const date = /^\s*(\d{4}([-/.])\d{1,2}\2\d{1,2}|\d{4}年\s*\d{1,2}月(\s*\d{1,2}日)?)\s*$/.test(item.text.normalize("NFKC"));
      if (date || (item.formula !== undefined && /TODAY\(|NOW\(|(改訂|変更|改定|更新)履歴!/.test(item.formula) && sheet === plan.cover)) set(item.id, "{{date}}", "date", item.text);
    }
  }

  // 記入済みの様式では、枠に書かれた文書名などが表紙にもそのまま書かれている。同じ文字の行を、同じ項目にする
  const known = [...written(form)].filter(([v]) => v.length > 1).sort((x, y) => y[0].length - x[0].length);
  for (const i of items(form, plan, plan.cover)) {
    if (plan.texts[i.id] || used(i.text).length || !i.text) continue;
    // 「サブシステム/機能」のように、1行に並べて書かれているものも分けて比べる
    const text = i.text.split(/([\n/／])/).map((part) => {
      const value = part.trim(), key = known.find(([v]) => v === value)?.[1];
      if (!key) return part;
      plan.samples[key] ||= value;
      return part.replace(value, () => `{{${key}}}`);
    }).join("");
    if (text !== i.text) plan.texts[i.id] = text;
  }

  // 題がまだ決まっていなければ、表紙のいちばん大きな文字を題にする
  const size = (i: Item) => { const s = form.sheets[i.sheet]!; return i.shape !== undefined ? s.shapes[i.shape]!.font.size ?? 0 : s.cells.get(`${i.range!.row},${i.range!.col}`)?.style.font?.size ?? 0; };
  const texts = items(form, plan, plan.cover).filter((i) => i.text.trim());
  if (!texts.some((i) => used(plan.texts[i.id] ?? i.text).includes("title"))) {
    const big = texts.filter((i) => !plan.texts[i.id] && !used(i.text).length && keyOf(i.text) === undefined && size(i) >= 14).sort((a, b) => size(b) - size(a))[0];
    // 何行もあるときは、「〇〇設計書」のような行だけを題にする
    const line = big?.text.split("\n").map((l) => l.trim()).filter(Boolean);
    const one = line && line.length > 1 ? line.find((l) => /(書|一覧|仕様|設計|定義|計画|報告)([(（].*[)）])?$/.test(l)) : undefined;
    if (big && one) set(big.id, big.text.replace(one, "{{title}}"), "title", one);
    else if (big) set(big.id, "{{title}}", "title", line!.join(" "));
  }
}

/** 様式のどこかに、見出しと並べて書かれている値。値から項目を引く */
function written(form: Form): Map<string, string> {
  const out = new Map<string, string>();
  const keys = new Set(["title", "project", "system", "subsystem", "function", "transaction", "document_id", "client"]);
  const add = (key: string | undefined, value: string) => { if (key && keys.has(key) && value.trim() && !out.has(value.trim())) out.set(value.trim(), key); };
  for (const s of form.sheets) {
    const list = blocks(s, Math.min(12, s.rowPx.length));
    for (const b of list) {
      const pair = /^([^:：\n]{1,12})[:：]\s*([^\n]+)$/.exec(b.text.trim());
      if (pair) add(keyOf(pair[1]!), pair[2]!);
      const right = list.find((r) => r.range.row === b.range.row && r.range.col === b.range.col + b.range.cols);
      if (right && keyOf(right.text) === undefined) add(keyOf(b.text), right.text.split("\n")[0]!);
    }
  }
  return out;
}

/** 1つのセルの中に、見出しと値、または [会社名] のような印があるもの */
function inside(text: string): { text: string; keys: [string, string][] } | undefined {
  const keys: [string, string][] = [];
  const marked = text.replace(/[\[［<＜〔]\s*([^\[\]［］【】<>＜＞〔〕\n]{1,20}?)\s*[\]］>＞〕]/g, (all, word: string) => {
    const key = keyOf(word);
    if (!key) return all;
    keys.push([key, ""]);
    return `{{${key}}}`;
  });
  if (keys.length) return { text: marked, keys };
  const version = /^(\s*第?\s*)([\d０-９]+([.．][\d０-９]+)*)(\s*版\s*)$/.exec(text) ?? /^(\s*(?:ver(?:sion)?|rev)\.?\s*)([\d０-９]+([.．][\d０-９]+)*)(\s*)$/i.exec(text);
  if (version) return { text: `${version[1]}{{version}}${version[4]}`, keys: [["version", version[2]!.normalize("NFKC")]] };
  const pair = /^([^:：\n]{1,12}[:：]\s*)([^\n]*)$/.exec(text);
  const key = pair && keyOf(pair[1]!);
  return key ? { text: `${pair[1]}{{${key}}}`, keys: [[key, pair[2]!]] } : undefined;
}

/** 数式が、ほかのシートの1つのセルだけを指しているとき、そのセルの itemId */
function pointed(form: Form, formula: string): string | undefined {
  const all = [...formula.replaceAll('INDIRECT("', "").matchAll(/(?:'([^']+)'|([^\s!'"(),=<>&+*/-]+))!\$?([A-Z]{1,3})\$?(\d+)/g)].map((m) => ({ sheet: m[1] ?? m[2]!, ref: `${Number(m[4]) - 1},${[...m[3]!].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1}` }));
  if (new Set(all.map((a) => `${a.sheet}!${a.ref}`)).size !== 1) return undefined;
  const sheet = form.sheets.findIndex((s) => s.name === all[0]!.sheet);
  return sheet < 0 ? undefined : `${sheet}/${all[0]!.ref}`;
}
