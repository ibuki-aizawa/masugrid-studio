// 名前付きセクション。原稿の <section class="名前"> … </section> を見つけ、足し、動かし、消す。見た目は、テーマの sections に名前ごとに持つ。
import { parseDocument } from "yaml";
import { givenOf, type Plan } from "./guess.ts";
import { RESERVED } from "../masugrid/src/theme.ts";
import { chapters, front, kinds, outline, setFront } from "./manuscript.ts";
import type { Column } from "./style.ts";

export interface SectionColumn { label: string; width?: number; align?: "left" | "center" | "right" }
type Values = Record<string, unknown>;
/** テーマの sections の1つ。書いていない項目は、デフォルトと同じ見た目になる */
export interface SectionLook {
  title?: string | null; numbering?: boolean; toc?: boolean; depth?: number; rows?: number;
  columns?: SectionColumn[]; text?: Values; headings?: Record<string, Values>; titles?: Values; table?: Values; list?: Values; code?: Values; quote?: Values;
}
/** 原稿の中の1か所。from と to は、開くタグと閉じるタグの行 */
export interface Place { name: string; from: number; to: number; head?: { line: number; text: string }; columns: string[] }

const OPEN = /^ {0,3}<section\b[^>]*?\bclass\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+))[^>]*>/i, CLOSE = /^ {0,3}<\/section\s*>/i;
export const isTag = (line: string) => /^\s*<\/?section\b/i.test(line);
const cells = (line: string) => line.trim().replace(/^\|/, "").replace(/(?<!\\)\|$/, "").split(/(?<!\\)\|/).map((c) => c.trim());

export function places(md: string): Place[] {
  const lines = md.split("\n"), kind = kinds(lines), marks = outline(md), out: Place[] = [];
  let open: { name: string; from: number } | undefined;
  lines.forEach((l, i) => {
    if (kind[i] === "code" || kind[i] === "front") return;
    const m = OPEN.exec(l), name = (m?.[1] ?? m?.[2] ?? m?.[3] ?? "").trim();
    if (name && !open) open = { name, from: i };
    if (open && (CLOSE.test(l) || /<\/section\s*>\s*$/i.test(l))) {
      const { from } = open, inside = marks.filter((x) => x.line > from && x.line < i), h = inside.find((x) => x.kind === "heading"), t = inside.find((x) => x.kind === "table");
      out.push({ name: open.name, from, to: i, ...(h && { head: { line: h.line, text: lines[h.line]!.replace(/^\s*#+\s*|\s*#*\s*$/g, "") } }), columns: t ? cells(lines[t.line]!) : [] });
      open = undefined;
    }
  });
  return out;
}

// ---- 用意した種類

export interface Preset { name: string; label: string; note: string; columns?: string[]; look: SectionLook; front?: boolean; lead?: string; body?: string }
export const PRESETS: Preset[] = [
  { name: "glossary", label: "用語集", note: "用語と意味の一覧", columns: ["用語", "意味"], front: true, look: { numbering: false, toc: false, columns: [{ label: "用語", width: 8 }, { label: "意味" }], rows: 12 } },
  { name: "references", label: "関連資料", note: "参照する資料の一覧", columns: ["No.", "資料名", "版", "備考"], front: true, look: { numbering: false, toc: false, columns: [{ label: "No.", width: 3, align: "center" }, { label: "資料名" }, { label: "版", width: 4, align: "center" }, { label: "備考", width: 9 }], rows: 10 } },
  { name: "screen", label: "画面定義", note: "1画面に1ページ。同じ形でそろう", columns: ["No.", "項目名", "種類", "必須", "桁数", "説明"], lead: "画面の目的を書きます。", look: { columns: [{ label: "No.", width: 3, align: "center" }, { label: "項目名", width: 7 }, { label: "種類", width: 5, align: "center" }, { label: "必須", width: 3, align: "center" }, { label: "桁数", width: 3, align: "right" }, { label: "説明" }] } },
  { name: "table", label: "テーブル定義", note: "1テーブルに1ページ", columns: ["No.", "論理名", "物理名", "型", "桁数", "必須", "備考"], lead: "テーブルの役割を書きます。", look: { columns: [{ label: "No.", width: 3, align: "center" }, { label: "論理名", width: 6 }, { label: "物理名", width: 6 }, { label: "型", width: 5 }, { label: "桁数", width: 3, align: "right" }, { label: "必須", width: 3, align: "center" }, { label: "備考" }] } },
  { name: "issues", label: "課題一覧", note: "課題、担当、期限、状態", columns: ["No.", "課題", "担当", "期限", "状態"], look: { numbering: false, columns: [{ label: "No.", width: 3, align: "center" }, { label: "課題" }, { label: "担当", width: 5 }, { label: "期限", width: 5, align: "center" }, { label: "状態", width: 4, align: "center" }], rows: 15 } },
  { name: "appendix", label: "別紙", note: "番号を付けない文章のページ", body: "別紙の内容を書きます。", look: { numbering: false } },
];
export const presetOf = (name: string) => PRESETS.find((p) => p.name === name);

// ---- 予約語

/** 動きが決まっている名前。used は動きのあるもの、held はこれから使うために空けてあるもの */
export const WORDS: Record<string, string> = { cover: "表紙", revisions: "変更履歴", toc: "目次", default: "デフォルト", figures: "図の一覧", tables: "表の一覧" };
export const isReserved = (name: string): boolean => RESERVED.has(name);
/** 自動で作る目次を、原稿に書く。場所を動かしたり、文章を足したりできるようになる */
export const writeToc = (md: string): { md: string; line: number } => splice(md.split("\n"), spot(md, true), [`<section class="toc">`, "{{ toc }}", "</section>"]);

// ---- セクションごとのデザイン

export type Design = "h1" | "h2" | "h3" | "body" | "table" | "titles";
export const DESIGNS: Record<Design, string> = { h1: "見出し1", h2: "見出し2", h3: "見出し3", body: "テキスト", table: "表", titles: "ページの題" };
/** そのセクションで変えられる項目 */
export const designsOf = (name: string): Design[] => (name === "toc" ? ["titles", "body"] : name === "revisions" ? ["titles", "body", "table"] : ["h1", "h2", "h3", "body", "table"]);
/** デフォルトから変えた所。変えていなければ undefined */
export function designOf(look: SectionLook | undefined, what: Design): Values | undefined {
  const v = what === "body" ? look?.text : what === "table" || what === "titles" ? look?.[what] : look?.headings?.[what];
  return v && Object.keys(v).length ? v : undefined;
}
/** 変えた所だけを書く。over がなければ、デフォルトに戻す */
export function setDesign(look: SectionLook, what: Design, over?: Values): void {
  const next = over && Object.fromEntries(Object.entries({ ...designOf(look, what), ...over }).filter(([, v]) => v !== undefined));
  const value = next && Object.keys(next).length ? next : undefined, key = what === "body" ? "text" : what;
  if (key === "text" || key === "table" || key === "titles") { if (value) look[key] = value; else delete look[key]; return; }
  const headings = { ...look.headings };
  if (value) headings[key] = value; else delete headings[key];
  if (Object.keys(headings).length) look.headings = headings; else delete look.headings;
}

// ---- 見た目

/** 直せる形で持つ。まだなければ、もとにしたテーマのものから始める */
export function looksOf(plan: Plan): Record<string, SectionLook> {
  return plan.sections ??= structuredClone((givenOf(plan)?.sections ?? {}) as Record<string, SectionLook>);
}
const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
/** 原稿に書いたセクションに、見た目を用意する。使わなくなった、直していないものは外し、表の見出しを変えたら列の名前も合わせる */
export function tidyLooks(plan: Plan, md: string): void {
  const list = places(md), looks = looksOf(plan), fixed = givenOf(plan)?.sections as Record<string, unknown> | undefined;
  if (list.some((p) => p.name === "toc")) plan.look.toc.use = true;
  if (list.some((p) => p.name === "revisions")) plan.look.history.use = true;
  for (const { name } of list) if (!isReserved(name)) looks[name] ??= structuredClone(presetOf(name)?.look ?? {});
  for (const [name, look] of Object.entries(looks)) {
    const mine = list.filter((p) => p.name === name), first = mine.find((p) => p.columns.length);
    if (!mine.length) { if (!fixed?.[name] && !plan.bands?.[name] && same(look, presetOf(name)?.look ?? {})) delete looks[name]; continue; }
    if (!look.columns) continue;
    const known = new Set(mine.flatMap((p) => p.columns)), at = first?.columns ?? [];
    look.columns = look.columns.length === at.length ? look.columns.map((c, i) => (known.has(c.label) ? c : { ...c, label: at[i]! })) : look.columns.filter((c) => known.has(c.label));
    look.columns = look.columns.filter((c, i, all) => c.label && all.findIndex((x) => x.label === c.label) === i);
    if (!look.columns.length) delete look.columns;
  }
}
/** 画面に出す名前 */
export function labelFor(name: string, list: readonly Place[], look?: SectionLook): string {
  const mine = list.filter((p) => p.name === name);
  return (mine.length === 1 ? mine[0]!.head?.text : undefined) ?? look?.title ?? presetOf(name)?.label ?? name;
}

// ---- 原稿を直す

const topOf = (md: string) => (chapters(md).title ? 2 : 1);
const bodyAt = (lines: string[]) => { const k = kinds(lines); let i = 0; while (i < lines.length && k[i] === "front") i++; return i; };
/** 空の行をはさんで、行の並びを差し込む。できた原稿と、差し込んだ先頭の行を返す */
function splice(lines: string[], at: number, block: string[]): { md: string; line: number } {
  const a = lines.slice(0, at), b = lines.slice(at);
  while (a.length && !a.at(-1)!.trim()) a.pop();
  while (b.length && !b[0]!.trim()) b.shift();
  const head = a.length ? [...a, ""] : [];
  return { md: [...head, ...block, "", ...b].join("\n").replace(/\n*$/, "\n"), line: head.length };
}
/** 前に置く種類は、先頭に並ぶセクションの次へ。ほかは、いちばん後ろへ */
function spot(md: string, early: boolean): number {
  const lines = md.split("\n"), { title } = chapters(md);
  if (!early) return lines.length;
  let at = title ? title.line + 1 : bodyAt(lines);
  for (const p of places(md)) if (!lines.slice(at, p.from).some((l) => l.trim())) at = p.to + 1; else break;
  return at;
}
export function addSection(md: string, what: { name: string; title: string; columns?: string[]; lead?: string; body?: string; front?: boolean }, after?: Place): { md: string; line: number } {
  const c = what.columns, block = [`<section class="${what.name}">`, "", `${"#".repeat(topOf(md))} ${what.title}`, ""];
  if (what.lead) block.push(what.lead, "");
  if (c) block.push(`| ${c.join(" | ")} |`, `| ${c.map(() => "---").join(" | ")} |`, `| ${c.map((l) => (l === "No." ? "1" : "")).join(" | ")} |`, "");
  else block.push(what.body ?? "内容を書きます。", "");
  block.push("</section>");
  return splice(md.split("\n"), after ? after.to + 1 : spot(md, Boolean(what.front)), block);
}
export function dropSection(md: string, p: Place): string {
  const lines = md.split("\n"), rest = lines.slice(p.to + 1);
  while (rest.length && !rest[0]!.trim()) rest.shift();
  return [...lines.slice(0, p.from), ...rest].join("\n").replace(/\n*$/, "\n");
}
/** 本文を、セクションと章のまとまりに分ける */
function parts(md: string): { start: number; end: number }[] {
  const lines = md.split("\n"), kind = kinds(lines), list = places(md), { title } = chapters(md), top = "#".repeat(topOf(md)), cuts = new Set<number>();
  const from = bodyAt(lines);
  lines.forEach((l, i) => { if (i >= from && kind[i] === "heading" && i !== title?.line && l.trimStart().startsWith(`${top} `) && !list.some((p) => i > p.from && i < p.to)) cuts.add(i); });
  for (const p of list) { cuts.add(p.from); cuts.add(p.to + 1); }
  const at = [...cuts].sort((a, b) => a - b);
  return at.map((start, i) => ({ start, end: at[i + 1] ?? lines.length })).filter((b) => lines.slice(b.start, b.end).some((l) => l.trim()));
}
/** ひとつ前か後ろの、章やセクションと入れ替える。動かせなければ undefined */
export function moveSection(md: string, p: Place, by: -1 | 1): { md: string; line: number } | undefined {
  const all = parts(md), i = all.findIndex((b) => b.start === p.from), other = all[i + by];
  if (i < 0 || !other) return undefined;
  const lines = md.split("\n"), block = lines.slice(p.from, p.to + 1);
  const rest = dropSection(md, p).split("\n");
  if (by < 0) return splice(rest, other.start, block);
  const text = lines.slice(other.start, other.end).join("\n").trim().split("\n"), at = rest.findIndex((_, n) => n >= p.from && text.every((l, k) => rest[n + k] === l));
  return at < 0 ? undefined : splice(rest, at + text.length, block);
}

// ---- 変更履歴。<section class="revisions"> の表として読み書きする

const clean = (s: string) => s.replace(/<br\s*\/?>/gi, "").replace(/\n/g, "").trim();
const escape = (s: string) => s.replace(/\n/g, "<br>").replace(/(?<!\\)\|/g, "\\|");
export function historyTable(columns: readonly { label: string; field: string }[], rows: readonly Record<string, string>[]): string[] {
  const line = (r: string[]) => `| ${r.join(" | ")} |`;
  return [line(columns.map((c) => clean(c.label))), line(columns.map(() => "---")), ...rows.map((r, i) => line(columns.map((c) => (c.field === "no" ? String(i + 1) : escape(r[c.field] ?? "")))))];
}
export const historySection = (columns: readonly { label: string; field: string }[], rows: readonly Record<string, string>[]) => [`<section class="revisions">`, "", ...historyTable(columns, rows), "", "</section>"].join("\n");
export function revisionsOf(md: string, columns: readonly Pick<Column, "label" | "field">[] = []): Record<string, string>[] {
  const p = places(md).find((p) => p.name === "revisions");
  if (!p) return front(md)?.revisions ?? [];
  const lines = md.split("\n"), t = outline(md).find((m) => m.kind === "table" && m.line > p.from && m.line < p.to);
  if (!t) return [];
  const keys = cells(lines[t.line]!).map((l) => columns.find((c) => clean(c.label) === clean(l))?.field ?? l), out: Record<string, string>[] = [];
  for (let i = t.line + 2; i < p.to && lines[i]!.includes("|"); i++) out.push(Object.fromEntries(cells(lines[i]!).map((v, k) => [keys[k] ?? `c${k}`, v.replace(/\\\|/g, "|")])));
  return out;
}
/** 履歴を書き換える。文書情報に書いてあれば、セクションの表に移す */
export function setRevisions(md: string, columns: readonly { label: string; field: string }[], rows: readonly Record<string, string>[]): string {
  const p = places(md).find((p) => p.name === "revisions");
  if (!p) {
    const bare = dropFront(md, "revisions"), lines = bare.split("\n"), { title } = chapters(bare);
    return splice(lines, title ? title.line + 1 : bodyAt(lines), historySection(columns, rows).split("\n")).md;
  }
  const lines = md.split("\n"), t = outline(md).find((m) => m.kind === "table" && m.line > p.from && m.line < p.to), table = historyTable(columns, rows);
  if (!t) return splice(lines, p.from + 1, table).md;
  let end = t.line; while (end < p.to && lines[end]!.includes("|")) end++;
  return [...lines.slice(0, t.line), ...table, ...lines.slice(end)].join("\n");
}
function dropFront(md: string, key: string): string {
  if (!front(md)?.revisions.length) return md;
  const m = /^---[ \t]*\r?\n([^]*?)\r?\n---[ \t]*(?:\r?\n|$)/.exec(md);
  if (!m) return setFront(md, key, []);
  const doc = parseDocument(m[1]!, { schema: "failsafe" }); doc.delete(key);
  return `---\n${doc.toString({ lineWidth: 0 })}---\n${md.slice(m[0].length)}`;
}
