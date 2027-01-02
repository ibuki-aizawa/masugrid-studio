// theme.yaml の文字と、画面で直す決めごと(Plan)を行き来する。
import { LineCounter, parseDocument } from "yaml";
import { SpecError } from "../masugrid/src/index.ts";
import { coerce, resolveTheme, type Theme } from "../masugrid/src/theme.ts";
import { cloneFrame, isBandSheet, type Band, type Bar, type Bars, type Mode } from "./bands.ts";
import { TEMPLATE, themeData } from "./build.ts";
import type { Plan } from "./guess.ts";
import { diff, eq, isMap, pick, type Json } from "./patch.ts";
import { places, type SectionLook } from "./sections.ts";
import { lookOf, turn } from "./scratch.ts";
import type { Form } from "./read.ts";

export interface Problem { line?: number; text: string }
export type Applied = { form: Form; plan: Plan } | { problems: Problem[] };

const alone = async (): Promise<Uint8Array> => { throw new SpecError("extends に書けるのは standard か mono です"); };
const HINTS: Record<string, string> = {
  TAB_AS_INDENT: "字下げにタブは使えません。半角スペースにしてください", DUPLICATE_KEY: "同じ項目が2回書かれています", MISSING_CHAR: "閉じるかっこか引用符、またはコロンが足りません",
  MULTILINE_IMPLICIT_KEY: "項目の後ろに、コロンがありません", BLOCK_AS_IMPLICIT_KEY: "字下げか、コロンの位置を確認してください", BAD_INDENT: "字下げがそろっていません",
};
/** 何行目か（0から）。なければ、いちばん近い上の項目の行 */
export function lineOf(text: string, path: readonly string[]): number | undefined {
  const lines = new LineCounter(), doc = parseDocument(text, { schema: "failsafe", lineCounter: lines });
  let at: number | undefined, node: unknown = doc.contents;
  for (const k of path) {
    const pair = (node as { items?: { key?: { value?: unknown; range?: number[] }; value?: unknown }[] } | null)?.items?.find((p) => String(p.key?.value) === k);
    const seq = !pair && /^\d+$/.test(k) ? (node as { items?: { range?: number[] }[] } | null)?.items?.[Number(k)] : undefined;
    if (!pair?.key?.range && !seq?.range) return at;
    at = lines.linePos((pair?.key?.range ?? seq!.range!)[0]!).line - 1;
    node = pair ? pair.value : seq;
  }
  return at;
}

/** YAML の文字を読み、画面の決めごとに移す。誤りがあれば、場所と直し方を返す */
export async function applyYaml(form: Form, old: Plan, text: string, md: string): Promise<Applied> {
  const lines = new LineCounter(), doc = parseDocument(text, { schema: "failsafe", lineCounter: lines });
  if (doc.errors.length) return { problems: doc.errors.slice(0, 3).map((e) => ({ line: lines.linePos(e.pos[0]).line - 1, text: HINTS[e.code] ?? "YAML の書き方に誤りがあります。コロン、字下げ、引用符を確認してください" })) };
  const own = coerce(doc.toJS()) ?? {};
  const bad = (path: string[], say: string) => ({ line: lineOf(text, path), text: `${path.length ? `${path.join(".")}: ` : ""}${say}` });
  if (!isMap(own)) return { problems: [bad([], "「項目: 値」の形で書いてください")] };
  let theme: Theme;
  try { theme = await resolveTheme(own, alone); } catch (e) {
    const [, ...list] = (e as Error).message.split("\n"), found = list.map((l) => /^ {2}([^:]+): (.*)$/.exec(l)).filter((m) => m !== null);
    if (!found.length) return { problems: [bad(["extends"], "standard か mono を書いてください")] };
    return { problems: found.slice(0, 5).map(([, at, why]) => {
      const path = at === "(全体)" ? [] : at!.split("."), key = /"([^"]+)"/.exec(why!)?.[1], unknown = key !== undefined && isMap(pick(own, path) ?? own) && key in ((path.length ? pick(own, path) : own) as Json);
      return unknown ? bad([...path, key], "この項目はありません。つづりか、字下げを確認してください") : bad(path, why!);
    }) };
  }
  const problems: Problem[] = [];
  if (own.excelTemplate !== TEMPLATE) problems.push(bad(["excelTemplate"], `${TEMPLATE} のままにしてください。表紙と枠の入った Excel を指しています`));
  if (theme.labels.cover !== "表紙") problems.push(bad(["labels", "cover"], "「表紙」のままにしてください。表紙の入ったシートの名前です"));
  if (theme.sheets.cover && old.cover < 0 && !old.base) problems.push(bad(["sheets", "cover"], "表紙にするシートを、先に左の「元の様式」から選んでください"));
  const shared = new Set(form.sheets.flatMap((s, i) => (isBandSheet(old, i) ? [s.name] : [])));
  for (const [name, v] of Object.entries(isMap(own.sections) ? own.sections : {})) {
    const frame = pick(v, ["frame"]);
    if (typeof frame === "string" && frame !== "default" && !shared.has(frame)) problems.push(bad(["sections", name, "frame"], `「${frame}」という枠はありません。書けるのは ${["default", "false", ...shared].join("、")} です`));
  }
  if (problems.length) return { problems };

  const plan: Plan = structuredClone({ ...old, yaml: undefined }), { name: _, excelTemplate: __, header, footer, revisions, cover, sections, ...rest } = own;
  delete plan.yaml;
  // 見た目
  plan.name = theme.name;
  plan.look = { ...lookOf(theme), found: plan.look.found };
  if (isMap(revisions)) Object.assign(plan.look.history, { columns: theme.revisions.columns, rows: theme.revisions.rows });
  else if (!theme.sheets.revisions) Object.assign(plan.look.history, { columns: old.look.history.columns, rows: old.look.history.rows }); // 出力しないあいだは、YAML に列が出ない
  const levels = Object.fromEntries((["h4", "h5", "h6"] as const).map((k) => { const { size, bold, color } = theme.headings[k]; return [k, { ...(pick(rest, ["headings", k]) as Json | undefined), size, bold, color }]; }));
  // 向き
  const way = theme.page.orientation;
  if (plan.base && way !== form.sheets[0]!.orientation) form = turn(form, plan, way);
  // セクション
  const looks: Record<string, SectionLook> = {}, was = old.bands ?? {}, bands: Record<string, Band> = {};
  for (const [name, v] of Object.entries(isMap(sections) ? sections : {})) {
    const { header: _, footer: __, frame: ___, ...look } = (v ?? {}) as Json;
    looks[name] = look as SectionLook;
  }
  for (const { name } of places(md)) if (name !== "toc" && name !== "revisions") looks[name] ??= {}; // 原稿で使っているものを YAML から消したら、デフォルトと同じ見た目にする
  plan.sections = looks;
  plan.parts = plan.parts.filter((p) => p.sheet < form.sheets.length);
  // デフォルトのヘッダーフッター
  const same = plan.more && eq(header, plan.more.header) && eq(footer, plan.more.footer) && !old.bars;
  if (same) Object.assign(rest, { ...(header !== undefined && { header }), ...(footer !== undefined && { footer }) });
  else if (plan.base || header !== undefined || footer !== undefined) plan.bars = { header: { ...theme.header }, footer: { ...theme.footer } };
  else delete plan.bars;
  // セクションのヘッダーフッター
  const usual: Bars = plan.bars ?? { header: { ...theme.header }, footer: { ...theme.footer } }, none: Bar = { left: "", center: "", right: "" };
  const bar = (v: unknown, k: keyof Bars): Bar => (isMap(v) ? { ...none, ...v } : v === false ? { ...none } : { ...usual[k] });
  const keep = (name: string, mode: Mode): Band => ({ ...structuredClone(was[name] ?? {}), mode });
  if (isMap(cover)) {
    const { header: h, footer: f } = cover, plain = (v: unknown) => v === undefined || v === "default";
    if (h === undefined && f === undefined) { /* 書いていなければ、表紙にもとから付いているもの */ }
    else if (h === false && f === false) bands.cover = keep("cover", "none");
    else if (plain(h) && plain(f)) bands.cover = keep("cover", "default");
    else bands.cover = { mode: "own", bars: { header: bar(h ?? false, "header"), footer: bar(f ?? false, "footer") } };
  }
  for (const [name, v] of Object.entries(isMap(sections) ? sections : {})) {
    const { header: h, footer: f, frame } = (v ?? {}) as Json, plain = (x: unknown) => x === undefined || x === "default", before = was[name];
    if (plain(h) && plain(f) && plain(frame)) { if (before) bands[name] = keep(name, "default"); continue; }
    if (h === false && f === false && (frame === false || (plain(frame) && plan.body < 0))) { bands[name] = keep(name, "none"); continue; }
    const at = typeof frame === "string" && frame !== "default" ? form.sheets.findIndex((s) => s.name === frame) : -1, source = at >= 0 ? Object.values(was).find((b) => b.sheet === at) : undefined;
    const band: Band = bands[name] = { mode: "own", bars: { header: bar(h === undefined && source?.bars ? source.bars.header : h, "header"), footer: bar(f === undefined && source?.bars ? source.bars.footer : f, "footer") } };
    if (at >= 0) { if (before?.sheet === at) Object.assign(band, { sheet: at, frame: before.frame }); else form = cloneFrame(form, plan, name, band, at, source!.frame); }
    else if (plain(frame) && plan.body >= 0) form = cloneFrame(form, plan, name, band); // 枠だけ継承する形は画面にないので、同じ枠を写す
  }
  for (const [name, b] of Object.entries(was)) if (!bands[name] && name !== "cover") bands[name] = { ...structuredClone(b), mode: "default" };
  const alive = new Set(Object.values(bands).map((b) => b.sheet));
  plan.parts = plan.parts.filter((p) => !Object.values(was).some((b) => b.sheet === p.sheet) || alive.has(p.sheet));
  plan.bands = bands;
  if (!Object.keys(bands).length) delete plan.bands;
  // 表紙
  plan.cover = theme.sheets.cover ? (plan.base ? 0 : plan.cover) : -1;
  // 画面で直さないところ
  const given: Json = { ...rest, headings: { ...(rest.headings as Json | undefined), ...levels }, ...(Object.keys(looks).length && { sections: looks }) };
  if (plan.base) plan.base = { ...given, extends: own.extends ?? "standard", cover: plan.base.cover, page: { ...(rest.page as Json | undefined), orientation: way, columns: pick(rest, ["page", "columns"]) ?? null } };
  else if (plan.more) plan.more = given;
  else plan.given = given;
  plan.yaml = { text, data: await matched(own, themeData(form, plan, Infinity, []), theme), follows: follows(theme) };
  return { form, plan };
}

const follows = ({ titles }: Theme) => (["size", "color"] as const).filter((k) => titles[k] === null);
/** 意味の比べ方。画面でも出力でも同じになる書き方の違いは、そろえておく */
const sense = (t: Theme): Json => ({
  ...t, titles: { ...t.titles, ...lookOf(t).titles }, cover: { header: t.cover.header ?? null, footer: t.cover.footer ?? null }, page: { ...t.page, columns: t.page.columns ?? null },
  revisions: t.sheets.revisions ? t.revisions : null,
});
/** 文字に書いてある設定と、画面から作った設定の、意味が違うところを除いた設定。除いたところは、次に書き出すときに文字へ書き込まれる */
async function matched(own: Json, data: Json, theme: Theme): Promise<Json> {
  const out = structuredClone(data), now = sense(await resolveTheme(data, alone));
  for (const { path } of diff(sense(theme), now)) {
    let to: unknown = out;
    for (const [i, k] of path.entries()) {
      if (!isMap(to)) break;
      if (i < path.length - 1 && isMap(to[k])) { to = to[k]; continue; }
      if (k in to) delete to[k]; else if (pick(own, path.slice(0, i + 1)) !== undefined) to[k] = pick(own, path.slice(0, i + 1));
      break;
    }
  }
  return out;
}

/** 開いたテーマの書き方を、そのまま使い続けられるようにする */
export async function keepYaml(form: Form, plan: Plan, text: string, own: Json): Promise<void> {
  const theme = await resolveTheme(own, alone);
  plan.yaml = { text, data: await matched(own, themeData(form, plan, Infinity, []), theme), follows: follows(theme) };
}
