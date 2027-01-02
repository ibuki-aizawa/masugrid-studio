// 原稿(Markdown)の読み書き。行の番号を保ったまま見出しと表を見つけ、先頭の文書情報と表を書き換える。
import { historySection } from "./sections.ts";
import { isMap as isNode, isScalar, parse, parseDocument, stringify } from "yaml";
import { FIELDS } from "../masugrid/src/parse.ts";

/** 飾りの記号と空白を除いた文字。Excel のセルの文字と比べるときに使う */
export const plain = (s: string) => s.normalize("NFKC").replace(/!?\[([^\]]*)\]\([^)]*\)/g, "$1").replace(/[\s*_`~#\\]/g, "");

export interface Mark { kind: "heading" | "table"; level: number; text: string; line: number }
/** 行ごとの種類。front は先頭の文書情報、code は囲みの中 */
export type Kind = "front" | "code" | "heading" | "table" | "quote" | "comment" | "";

/** 行ごとの種類を決める。画面の色分けと、見出しと表を探すのに使う */
export function kinds(lines: readonly string[]): Kind[] {
  const out: Kind[] = [];
  let i = 0, fence = "", note = false;
  if (/^---\s*$/.test(lines[0] ?? "")) {
    const end = lines.findIndex((l, n) => n > 0 && /^---\s*$/.test(l));
    if (end > 0) for (; i <= end; i++) out.push("front");
  }
  for (; i < lines.length; i++) {
    const l = lines[i]!, mark = note ? undefined : /^ {0,3}(```+|~~~+)/.exec(l)?.[1];
    if (mark && (!fence || (mark.startsWith(fence) && /^ {0,3}[`~]+\s*$/.test(l)))) { fence = fence ? "" : mark; out.push("code"); continue; }
    if (fence) { out.push("code"); continue; }
    if (note || /^ {0,3}<!--/.test(l)) { note = !l.includes("-->"); out.push("comment"); continue; }
    out.push(/^ {0,3}#{1,6}\s/.test(l) ? "heading" : /^ {0,3}\|/.test(l) ? "table" : /^ {0,3}>/.test(l) ? "quote" : "");
  }
  return out;
}

/** 見出しと表を、上から順に。line は 0 始まりの行 */
export function outline(md: string): Mark[] {
  const lines = md.split(/\r?\n/), kind = kinds(lines);
  return lines.flatMap((l, line): Mark[] => {
    if (kind[line] === "table" && kind[line - 1] !== "table" && kind[line + 1] === "table") return [{ kind: "table", level: 0, text: "", line }];
    const m = kind[line] === "heading" ? /^ {0,3}(#{1,6})\s+(.+?)\s*#*\s*$/.exec(l) : null;
    return m ? [{ kind: "heading", level: m[1]!.length, text: plain(m[2]!), line }] : [];
  });
}

// ---- 先頭の文書情報(front matter)

/** 変更履歴の欄は、まだ文書情報に書き込む。その書き方が古いという注意は、使う人には直せないので見せない */
export const byStudio = (warning: string): boolean => warning.startsWith("front matter の revisions は非推奨");

/** 原稿に書かれた Masugrid の版が、ここで使っている版と違うという注意。エクスポートする前にも見せる */
export const onVersion = (warning: string): boolean => /^この原稿は Masugrid \S+ 向けです|^front matter の masugrid を/.test(warning);
/** variables の外に書いた変数への注意から、その変数の名前を取り出す */
export const looseIn = (warning: string): string[] => /^front matter の直下に書いた (.+) を差し込みに使うのは非推奨/.exec(warning)?.[1]!.split("、") ?? [];

/** Masugrid が決めている項目。ほかの変数は variables の中に書く */
const OWN = new Set([...FIELDS, "theme", "masugrid", "ctrf", "revisions", "approval", "variables"]);
/** 値の並びを、front matter に書く形にする */
export function nest(values: Record<string, unknown>): Record<string, unknown> {
  const all = Object.entries(values), rest = all.filter(([k]) => !OWN.has(k));
  return { ...Object.fromEntries(all.filter(([k]) => OWN.has(k))), ...(rest.length && { variables: Object.fromEntries(rest) }) };
}

const FRONT = /^---[ \t]*\r?\n(?:([^]*?)\r?\n)?---[ \t]*(?:\r?\n|$)/;
/** fields は変換で差し込まれる値。決まった項目と、variables の中と外の変数 */
export interface Front { fields: Record<string, string>; revisions: Record<string, string>[] }
/** 書き換えない値は、0042 のような書き方も元のまま残す */
const KEEP = { schema: "failsafe" } as const;
const isMap = (v: unknown): v is Record<string, unknown> => typeof v === "object" && v !== null && !Array.isArray(v);
const strings = (v: Record<string, unknown>) => Object.fromEntries(Object.entries(v).filter((e): e is [string, string] => typeof e[1] === "string"));

/** 文書情報を読む。書き方が違って読めないときは undefined */
export function front(md: string): Front | undefined {
  const m = FRONT.exec(md);
  if (!m) return { fields: {}, revisions: [] };
  let v: unknown;
  try { v = parse(m[1] ?? "", { schema: "failsafe" }); } catch { return undefined; }
  if (v === null || v === undefined || v === "") return { fields: {}, revisions: [] };
  if (!isMap(v)) return undefined;
  const own = isMap(v.variables) ? strings(v.variables) : {};
  return { fields: { ...strings(v), ...Object.fromEntries(Object.entries(own).filter(([k]) => !FIELDS.has(k))) }, revisions: Array.isArray(v.revisions) ? v.revisions.filter(isMap).map(strings) : [] };
}
/** 1つの項目だけを書き換える。ほかの項目の並びとコメントは残す。読めない文書情報には触れない。新しい変数は variables の中に足す */
export function setFront(md: string, key: string, value: string | Record<string, string>[]): string {
  const m = FRONT.exec(md), doc = parseDocument(m?.[1] ?? "", KEEP);
  if (doc.errors.length || (doc.contents !== null && !isMap(doc.toJS()))) return md;
  const inside = !OWN.has(key) && (doc.hasIn(["variables", key]) || !doc.has(key)), at = inside ? ["variables", key] : [key];
  if (inside && !isNode(doc.get("variables"))) doc.set("variables", doc.createNode({}));
  const old = doc.contents && doc.getIn(at, true) as { value?: unknown; source?: string } | undefined;
  if (typeof value === "string" && typeof old?.value !== "object" && (old?.source ?? "") === value && old) return md;
  doc.setIn(at, isScalar(old) && typeof value === "string" ? value : doc.createNode(value));
  const node = doc.getIn(at, true);
  if (typeof value === "string" && isScalar(node) && (node.type ?? "PLAIN") === "PLAIN" && /^"/.test(stringify(value))) node.type = "QUOTE_DOUBLE"; // 1.0 のような値は、ほかのツールでも文字として読めるように囲む
  return `---\n${doc.toString({ lineWidth: 0 })}---\n${m ? md.slice(m[0].length) : `\n${md}`}`;
}
/** variables の外に書いた変数を、値の書き方を変えずに中へ移す */
export function gather(md: string, keys: readonly string[]): string {
  const m = FRONT.exec(md), doc = parseDocument(m?.[1] ?? "", KEEP);
  if (!m || doc.errors.length || !isNode(doc.contents)) return md;
  if (!isNode(doc.get("variables"))) doc.set("variables", doc.createNode({}));
  for (const k of keys) { if (!doc.hasIn(["variables", k])) doc.setIn(["variables", k], doc.get(k, true)); doc.delete(k); }
  return `---\n${doc.toString({ lineWidth: 0 })}---\n${md.slice(m[0].length)}`;
}
const HASH = /^( {0,3}#+\s+)(.+?)(\s*#*\s*)$/;
/** 変換したときと同じ数え方の見出しと表。「# 文書名」の下に「## 章」が続く書き方では、# を章に数えず、title に入れる */
export function chapters(md: string): { marks: Mark[]; title?: Mark } {
  const all = outline(md), heads = all.filter((m) => m.kind === "heading"), tops = heads.filter((m) => m.level === 1), named = plain(front(md)?.fields.title ?? "");
  const only = tops.length === 1 && heads.some((m) => m.level === 2) ? tops[0]! : undefined, lines = md.split(/\r?\n/), kind = only && kinds(lines);
  const title = only && (named ? only.text === named : lines.findIndex((l, i) => kind![i] !== "front" && l.trim()) === only.line) ? only : undefined;
  const marks = all.filter((m) => m !== title), shift = Math.min(...marks.filter((m) => m.level).map((m) => m.level)) - 1;
  return { marks: marks.map((m) => (m.level ? { ...m, level: m.level - shift } : m)), ...(title && { title }) };
}
/** 文書名。front matter になければ、先頭の「# 」を使う */
export function titleOf(md: string): string {
  const said = front(md)?.fields.title?.trim();
  if (said) return said;
  const { title } = chapters(md);
  return title ? HASH.exec(md.split(/\r?\n/)[title.line]!)?.[2] ?? "" : "";
}
/** 文書名を変える。本文の先頭の「# 」が文書名なら、そこも変える */
export function setTitle(md: string, to: string): string {
  const { title } = chapters(md), lines = md.split("\n");
  if (title && to.trim()) lines[title.line] = lines[title.line]!.replace(HASH, (_, a: string) => a + to.trim());
  const next = lines.join("\n");
  return title && front(md)?.fields.title === undefined ? next : setFront(next, "title", to);
}
/** 表紙や枠に入る値。書かれていない変数は、変換したときと同じように空にする */
export const valuesOf = (md: string, keys: readonly string[]): Record<string, string> => {
  const said = front(md)?.fields ?? {};
  return { ...Object.fromEntries(keys.map((k) => [k, " "])), ...Object.fromEntries(Object.entries(said).filter(([, v]) => v.trim())), title: titleOf(md) || " " };
};

/** 新しい文書の、書き始めの原稿。keys は、テーマが使う変数 */
export function starter(keys: readonly string[], columns: readonly { label: string; field: string }[], today: string, keep: Record<string, string> = {}): string {
  const first: Record<string, string> = { title: "新しい仕様書", version: "1.0", date: today, updated: today };
  const info: Record<string, unknown> = {};
  for (const k of new Set(["title", ...keys])) if (k !== "sheet") info[k] = first[k] ?? keep[k] ?? "";
  const log = columns.length ? `${historySection(columns, [Object.fromEntries(columns.map(({ field: c }) => [c, ({ version: "1.0", date: today, description: "新規作成", kind: "新規", author: keep.author ?? "" } as Record<string, string>)[c] ?? ""]))])}\n\n` : "";
  return `---\n${stringify(nest(info), { lineWidth: 0 })}---\n\n${log}# はじめに\n\n## 目的\n\nこの文書の目的を書きます。\n\n## 用語\n\n| 用語 | 意味 |\n| --- | --- |\n|  |  |\n\n# 機能\n\n## 機能の一覧\n\n- \n`;
}

const PICTURE = /(!\[[^\]]*\]\(\s*<?)([^)>"]+?)(?=>?\s*(?:"[^"]*")?\s*\))/g;
const isFile = (path: string) => !/^(https?|data):/i.test(path);
const isText = (kind: Kind | undefined) => kind !== "code" && kind !== "front" && kind !== "comment";
/** 原稿に書かれた画像の場所と、その行。http の画像は、変換できないので含めない */
export function placed(md: string): { path: string; line: number }[] {
  const lines = md.split(/\r?\n/), kind = kinds(lines), body = lines.map((l, i) => (isText(kind[i]) ? l : "")).join("\n");
  return [...body.matchAll(PICTURE)].filter((m) => isFile(m[2]!)).map((m) => ({ path: m[2]!, line: body.slice(0, m.index).split("\n").length - 1 }));
}
export const pictures = (md: string): string[] => [...new Set(placed(md).map((p) => p.path))];
/** 画像の名前を変えたときに、原稿の中の書き方も合わせる */
export function renamePicture(md: string, from: string, to: string): string {
  const lines = md.split("\n"), kind = kinds(lines);
  return lines.map((l, i) => (isText(kind[i]) ? l.replace(PICTURE, (all, head: string, path: string) => (isFile(path) && nameOf(path) === from ? head + path.replace(/[^\\/]*$/, "") + inLink(to) : all)) : l)).join("\n");
}
/** 画像を原稿に書くときの、リンクに使えない文字を置き換えた名前 */
export const inLink = (name: string) => name.replace(/[\s()<>"%#?\\]/g, (c) => `%${c.charCodeAt(0).toString(16).toUpperCase().padStart(2, "0")}`);
/** 画像の名前。フォルダーが違っても、同じ名前なら同じ画像とみなす */
export const nameOf = (path: string) => { let p = path; try { p = decodeURIComponent(path); } catch { /* % を含む名前 */ } return p.replace(/^.*[\\/]/, "").normalize("NFC"); };

// ---- 表

const cellsOf = (line: string) => line.trim().replace(/^\|/, "").replace(/(?<!\\)\|$/, "").split(/(?<!\\)\|/).map((c) => c.trim());
const wide = (s: string) => [...s].reduce((n, c) => n + (/[\u1100-\u115f\u2e80-\ua4cf\uac00-\ud7a3\uf900-\ufaff\ufe30-\ufe6f\uff00-\uff60\uffe0-\uffe6]/.test(c) ? 2 : 1), 0);
/** 表を、縦の線がそろうように書く */
function table(rows: string[][]): string[] {
  const n = Math.max(...rows.map((r) => r.length)), all = rows.map((r) => Array.from({ length: n }, (_, i) => r[i] ?? ""));
  const width = Array.from({ length: n }, (_, i) => Math.min(40, Math.max(3, ...all.filter((_, y) => y !== 1).map((r) => wide(r[i]!)))));
  return all.map((r, y) => `| ${r.map((c, i) => {
    if (y !== 1) return c + " ".repeat(Math.max(0, width[i]! - wide(c)));
    const [l, e] = [c.startsWith(":"), c.length > 1 && c.endsWith(":")];
    return `${l ? ":" : ""}${"-".repeat(width[i]! - Number(l) - Number(e))}${e ? ":" : ""}`;
  }).join(" | ")} |`);
}
/** Excel などからコピーした、タブ区切りの文字を表にする。表でなければ undefined */
export function fromTsv(text: string): string | undefined {
  const body = text.replace(/\r\n?/g, "\n").replace(/\n$/, "");
  if (!body.includes("\t")) return undefined;
  const rows: string[][] = [[""]];
  let quoted = false;
  for (let i = 0; i < body.length; i++) { // 改行を含むセルは "" で囲まれている
    const c = body[i]!, row = rows.at(-1)!;
    if (quoted) { if (c !== '"') row[row.length - 1] += c; else if (body[i + 1] === '"') { row[row.length - 1] += c; i++; } else quoted = false; }
    else if (c === '"' && row.at(-1) === "") quoted = true;
    else if (c === "\t") row.push("");
    else if (c === "\n") rows.push([""]);
    else row[row.length - 1] += c;
  }
  const n = rows[0]!.length;
  if (rows.filter((r) => r.length === n).length < rows.length * 0.8) return undefined; // 字下げにタブを使っただけの文章
  const safe = rows.map((r) => r.map((c) => c.trim().replace(/\|/g, "\\|").replace(/\n+/g, "<br>")));
  return table([safe[0]!, safe[0]!.map(() => "---"), ...safe.slice(1)]).join("\n");
}

export interface Edit { text: string; at: number }
export interface Grid { from: number; to: number; rows: string[][]; row: number; col: number }
/** カーソルのある表と、その何行目の何列目か */
export function tableAt(text: string, pos: number): Grid | undefined {
  const lines = text.split("\n"), kind = kinds(lines), line = text.slice(0, pos).split("\n").length - 1;
  if (kind[line] !== "table") return undefined;
  let from = line, to = line;
  while (kind[from - 1] === "table") from--;
  while (kind[to + 1] === "table") to++;
  const rows = lines.slice(from, to + 1).map(cellsOf);
  if (rows.length < 2 || !rows[1]!.every((c) => /^:?-+:?$/.test(c))) return undefined;
  const before = text.slice(text.lastIndexOf("\n", pos - 1) + 1, pos).trimStart().replace(/^\|/, "");
  return { from, to, rows, row: line - from, col: Math.min(rows[0]!.length - 1, before.split(/(?<!\\)\|/).length - 1) };
}
/** 表を書き戻し、row と col のセルの先頭にカーソルを置く */
function write(text: string, g: Grid, row: number, col: number): Edit {
  const lines = text.split("\n"), next = table(g.rows);
  lines.splice(g.from, g.to - g.from + 1, ...next);
  const head = lines.slice(0, g.from + row).reduce((n, l) => n + l.length + 1, 0), cell = next[row]!.split(/(?<!\\)\|/), value = cell[col + 1] ?? "";
  return { text: lines.join("\n"), at: head + cell.slice(0, col + 1).reduce((n, c) => n + c.length + 1, 0) + Math.min(1, value.length) + value.trim().length };
}
export type TableStep = "next" | "prev" | "rowAdd" | "rowDrop" | "colAdd" | "colDrop" | "tidy";
export function editTable(text: string, pos: number, step: TableStep): Edit | undefined {
  const g = tableAt(text, pos);
  if (!g) return undefined;
  const n = g.rows[0]!.length, blank = () => Array.from({ length: n }, () => "");
  let { row, col } = g;
  const skip = () => { if (row === 1) row = step === "prev" ? 0 : 2; };
  if (step === "next") { if (++col >= n) { col = 0; row++; } skip(); if (row >= g.rows.length) g.rows.push(blank()); }
  if (step === "prev") { if (--col < 0) { if (!row) { col = 0; } else { col = n - 1; row--; } } skip(); }
  if (step === "rowAdd") { row = Math.max(2, row + 1); g.rows.splice(row, 0, blank()); col = 0; }
  if (step === "rowDrop") { if (row < 2) return undefined; g.rows.splice(row, 1); row = Math.min(row, g.rows.length - 1); skip(); if (row >= g.rows.length) row = 0; }
  if (step === "colAdd") { col++; g.rows.forEach((r, y) => r.splice(col, 0, y === 1 ? "---" : "")); if (row === 1) row = 0; }
  if (step === "colDrop") { if (n < 2) return undefined; for (const r of g.rows) r.splice(col, 1); col = Math.min(col, n - 2); }
  return write(text, g, row, col);
}

/** 箇条書きの途中で改行したときに、次の行の先頭に置く印。空の項目なら、印を消して終える */
export function enter(text: string, pos: number): Edit | undefined {
  const from = text.lastIndexOf("\n", pos - 1) + 1, m = /^(\s*)([-*+]|(\d+)([.)]))( \[[ xX]\])?(\s+)/.exec(text.slice(from, pos));
  if (!m) return undefined;
  const end = text.indexOf("\n", pos), rest = text.slice(from + m[0].length, end < 0 ? undefined : end);
  if (!rest.trim()) return { text: text.slice(0, from) + text.slice(from + m[0].length), at: from };
  const next = `\n${m[1]}${m[3] ? Number(m[3]) + 1 + m[4]! : m[2]}${m[5] ? " [ ]" : ""}${m[6]}`;
  return { text: text.slice(0, pos) + next + text.slice(pos), at: pos + next.length };
}
/** 選んだ行の先頭に、印を付けるか外す。見出しは、押すたびに深くなる */
export function prefix(text: string, from: number, to: number, what: "heading" | "bullet" | "number"): Edit & { from: number } {
  const start = text.lastIndexOf("\n", from - 1) + 1, stop = text.indexOf("\n", to), end = stop < 0 ? text.length : stop;
  const lines = text.slice(start, end).split("\n");
  let next: string[];
  if (what === "heading") next = lines.map((l) => { const m = /^(#{1,6})\s+/.exec(l); return !m ? `# ${l}` : m[1]!.length >= 3 ? l.slice(m[0].length) : `#${l}`; });
  else {
    const mark = what === "bullet" ? /^(\s*)[-*+]\s+/ : /^(\s*)\d+[.)]\s+/, on = lines.every((l) => !l.trim() || mark.test(l));
    next = lines.map((l, i) => (on ? l.replace(mark, "$1") : !l.trim() && lines.length > 1 ? l : l.replace(/^(\s*)(?:[-*+]\s+|\d+[.)]\s+)?/, (_, s: string) => `${s}${what === "bullet" ? "-" : `${i + 1}.`} `)));
  }
  const body = next.join("\n"), at = start + body.length;
  return { text: text.slice(0, start) + body + text.slice(end), at, from: lines.length > 1 ? start : at };
}
/** 段落として差し込む。前と後ろに空行を入れる */
export function insert(text: string, pos: number, block: string): Edit {
  const before = text.slice(0, pos).replace(/[ \t]+$/, ""), after = text.slice(pos).replace(/^[ \t]+/, "");
  const head = !before ? "" : before.endsWith("\n\n") ? "" : before.endsWith("\n") ? "\n" : "\n\n", tail = after.startsWith("\n\n") ? "" : after.startsWith("\n") ? "\n" : "\n\n";
  return { text: before + head + block + tail + after, at: (before + head + block).length };
}
/** front matter の中なら、本文の先頭へずらす */
export const inBody = (text: string, pos: number) => Math.max(pos, FRONT.exec(text)?.[0].length ?? 0);

/** 読み込んだファイルを文字にする。日本の Windows で作ったものは Shift_JIS のことがある */
export function decode(data: Uint8Array): string {
  let text: string;
  try { text = new TextDecoder("utf-8", { fatal: true }).decode(data); } catch { text = new TextDecoder("shift_jis").decode(data); }
  return text.replace(/^\ufeff/, "").replace(/\r\n?/g, "\n");
}
