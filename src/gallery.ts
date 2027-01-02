// ギャラリーへの投稿の形。ギャラリーは YAML だけを受け付けるので、雛形(template.xlsx)に入っている表紙と枠は送れない。
// 送れる形の YAML を作り、載らないものと、公開される文字を、進む前に見せられるようにする。
import { Document, isScalar, visit } from "yaml";
import { builtinThemes, type Theme } from "../masugrid/src/theme.ts";
import { isMap, merge, type Json } from "./build.ts";
import type { Plan } from "./guess.ts";
import { labelOf, used } from "./keys.ts";
import type { Part } from "./parts.ts";
import type { Form } from "./read.ts";
import { coverParts, mainColor, STARTS } from "./scratch.ts";

export const GALLERY = "https://ibuki-aizawa.github.io/masugrid-themes/";
const MAX_NAME = 20; // ギャラリーの決まり(masugrid-themes の src/check.ts)と同じ

export interface Entry {
  yaml: string;
  /** ギャラリーには載らないもの、形が変わるもの */
  left: string[];
  /** 使う人に要るもの */
  needs: string[];
  /** 名前のほかに公開される、自分で決めた文字 */
  words: [string, string][];
}

/** ギャラリーの一覧に出せない名前なら、その理由 */
export function nameProblem(name: string): string | undefined {
  const v = name.trim();
  if (!v) return "ギャラリーでの表示名を入力してください";
  if (v.length > MAX_NAME) return `名前は ${MAX_NAME} 文字までです（いま ${v.length} 文字）`;
  if (STARTS.some((s) => s.name.toLowerCase() === v.toLowerCase())) return `「${v}」は、もうあるテーマの名前です。別の名前にしてください`;
  return undefined;
}

/** 投稿のページへ YAML を渡す住所。# より後ろはサーバーへ送られない */
export const submitUrl = (yaml: string): string => `${GALLERY}submit.html#theme=${encodeURIComponent(yaml)}`;

export function galleryEntry(form: Form, plan: Plan, data: Json, name: string): Entry {
  const left: string[] = [], needs: string[] = [];
  const { extends: parent, excelTemplate: _, ...own } = data;
  const base = merge(builtinThemes.standard as Json, builtinThemes[String(parent)] as Json);
  const main = form.sheets[plan.body] ?? form.sheets[plan.cover] ?? form.sheets[0]!;
  const landscape = main.orientation === "landscape";
  let theme: Json = { ...own, name: name.trim(), cover: coverOf(plan, base.cover as Json) };
  if (!plan.base) theme.page = { orientation: main.orientation, gridlines: main.gridlines };

  // 枠を付けると、ヘッダーは空になる。枠は送れないので、ヘッダーを元に戻す
  if (plan.body >= 0 && plan.bars && !Object.values(plan.bars.header).some((v) => v.trim())) { const { header: __, ...rest } = theme; theme = rest; }
  const revisions = theme.revisions as Theme["revisions"] | undefined;
  if (revisions?.columns) {
    const columns = narrow(revisions.columns, landscape ? 58 : 38);
    if (columns !== revisions.columns) left.push("変更履歴の列の幅は、標準の用紙に入るように狭めます");
    theme.revisions = { ...revisions, columns };
  }

  if (!plan.base) {
    left.push(...[[plan.cover, "表紙"], [plan.body, "枠"]].flatMap(([i, what]) => (form.sheets[i as number] ? [`インポートした様式の${what}（「${form.sheets[i as number]!.name}」のシート）`] : [])));
    left.push("様式の余白と、セルのサイズ");
  } else {
    if (plan.cover >= 0) left.push(...lostCover(form, plan, merge(base, theme) as Theme));
    if (plan.body >= 0) left.push("各ページの上の枠。代わりに、ヘッダーに印刷します");
  }

  // セクションごとの枠も雛形に入っているので、印刷する文字だけを送る
  const framed = Object.entries(isMap(theme.sections) ? theme.sections : {}).filter(([, v]) => isMap(v) && typeof v.frame === "string").map(([n]) => n);
  if (framed.length) {
    theme.sections = Object.fromEntries(Object.entries(theme.sections as Json).map(([n, v]) => [n, framed.includes(n) ? (({ frame: __, ...rest }) => rest)(v as Json) : v]));
    left.push(`セクションの枠（${framed.join("、")}）。ヘッダーとフッターの文字だけが載ります`);
  }

  const diff = differ(theme, base);
  if (isMap(diff.revisions)) needs.push("変更履歴の列や行数を変えたので、CLI で使う人には、npm の 0.2.0 の次の版が要ります。");
  return { yaml: write({ name: theme.name, extends: parent, ...diff }), left, needs, words: wordsOf(diff) };
}

/** 表紙の組み方。題と副題の文字、押印欄の見出しは、画面で決めたものを写す */
function coverOf(plan: Plan, base: Json): Json {
  const cover: Json = { ...base, ...(plan.base ? plan.base.cover as Json : { lineColor: mainColor(plan), fill: mainColor(plan) }) };
  if (!plan.base) return cover;
  const parts = plan.parts.filter((p) => p.sheet === plan.cover), size = (v: number | undefined, or: unknown) => (v ? Math.min(60, Math.max(10, v)) : or);
  const find = (key: string) => parts.find((p) => p.kind === "text" && p.text.trim() === `{{${key}}}`);
  const head = find("title"), sub = find("subtitle"), stamps = parts.find((p) => p.kind === "stamps");
  if (head?.kind === "text") Object.assign(cover, { titleSize: size(head.font.size, cover.titleSize), titleColor: head.font.color ?? cover.titleColor });
  if (sub?.kind === "text") Object.assign(cover, { subtitleSize: size(sub.font.size, cover.subtitleSize), subtitleColor: sub.font.color ?? cover.subtitleColor });
  cover.approval = stamps?.kind === "stamps" ? stamps.names.filter((n) => n.trim()).slice(0, 6) : [];
  return cover;
}

const LAYOUTS: Record<Theme["cover"]["layout"], string> = { center: "題名を中央に置いた形", band: "色の帯の形", side: "左の柱の形", plain: "余白の形", formal: "二重線の枠の形" };
const short = (s: string) => { const t = s.replace(/\s+/g, " ").trim(); return t.length > 20 ? `${t.slice(0, 20)}…` : t; };
const words = (text: string) => short(text.replace(/\{\{\s*([\w.-]+)\s*\}\}/g, (_, k: string) => labelOf(k)));

/** いまの表紙を、ギャラリーで付く決まった形の表紙と比べ、なくなるものを挙げる */
function lostCover(form: Form, plan: Plan, theme: Theme): string[] {
  const s = form.sheets[plan.cover]!, usual = coverParts(theme, s.colPx.length, s.rowPx.length);
  const own = plan.parts.filter((p) => p.sheet === plan.cover), out: string[] = [];
  const same = (a: Part, b: Part) => a.kind === b.kind && (a.kind !== "text" || a.text.trim() === (b as typeof a).text.trim());
  const look = (p: Part, colors = false) => { const { id: _, ...rest } = p; return JSON.stringify(rest, (k, v: unknown) => (!colors && (k === "color" || k === "fill") ? undefined : isMap(v) ? Object.fromEntries(Object.entries(v).sort(([a], [b]) => a.localeCompare(b))) : v)); };
  const rest = [...usual];
  let moved = Boolean(plan.area[plan.cover]), tinted = false, shapes = 0;
  for (const p of own) {
    const exact = rest.findIndex((u) => same(p, u) && look(p) === look(u)), i = exact >= 0 ? exact : rest.findIndex((u) => same(p, u));
    if (i >= 0) { if (exact < 0) moved = true; else if (look(p, true) !== look(rest[i]!, true)) tinted = true; rest.splice(i, 1); continue; }
    if (p.kind === "image") out.push(`表紙の画像${p.alt ? `「${short(p.alt)}」` : ""}`);
    else if (p.kind === "stamps") out.push(`表紙の押印欄（${short(p.names.join("、"))}）`);
    else if (p.text.trim()) out.push(`表紙の${used(p.text).length ? "変数" : "テキスト"}「${words(p.text)}」`);
    else shapes++;
  }
  if (shapes) out.push(`表紙の四角と線 ${shapes} 個`);
  if (moved || rest.length || out.length) out.push(`表紙のレイアウト。ギャラリーでは、${LAYOUTS[theme.cover.layout]}に決まります`);
  else if (tinted) out.push("表紙の一部のテキストと線の色");
  return out;
}

type Columns = NonNullable<Theme["revisions"]["columns"]>;
/** 列の幅を、本文の幅に入るまで同じ割合で狭める */
function narrow(columns: Columns, width: number): Columns {
  const total = columns.reduce((n, c) => n + (c.width ?? 1), 0);
  if (total <= width) return columns;
  return columns.map((c) => ({ ...c, width: Math.max(1, Math.floor(((c.width ?? 1) * width) / total)) }));
}

/** 基のテーマと違うところだけを残す */
function differ(theme: Json, base: Json): Json {
  const out: Json = {};
  for (const [k, v] of Object.entries(theme)) {
    const b = base[k];
    if (isMap(v) && isMap(b)) { const d = k === "variables" ? v : differ(v, b); if (Object.keys(d).length) out[k] = d; } else if (JSON.stringify(v) !== JSON.stringify(b)) out[k] = v;
  }
  return out;
}

/** 名前のほかに YAML に残る、自分で決めた文字 */
function wordsOf(diff: Json): [string, string][] {
  const out: [string, string][] = [], add = (label: string, v: unknown) => { if (typeof v === "string" && v.trim()) out.push([label, v.trim()]); };
  const { labels, header, footer, revisions, cover } = diff as { labels?: Json; header?: Json; footer?: Json; revisions?: { columns?: Columns | null }; cover?: { approval?: string[] } };
  add("変更履歴のシート名", labels?.revisions); add("目次のシート名", labels?.toc);
  for (const [bar, name] of [[header, "ヘッダー"], [footer, "フッター"]] as const) for (const v of Object.values(bar ?? {})) add(name, v);
  add("変更履歴の列", revisions?.columns?.map((c) => c.label).join("、"));
  add("押印欄", cover?.approval?.join("、"));
  return out;
}

/** 中身が値だけのまとまりは、1行に書く */
function write(theme: Json): string {
  const doc = new Document(theme);
  visit(doc, { Map(key, node, path) { if (path.length > 1 && node.items.length < 10 && node.items.every((i) => isScalar(i.value))) node.flow = true; else if (key === null) node.flow = false; } });
  return doc.toString({ lineWidth: 0 });
}
