// 右の欄。選んでいるものの、直せるところを並べる。
import { strToU8, zipSync } from "fflate";
import { xlsxName } from "../masugrid/web/filename.ts";
import { placeholders, TEMPLATE, type Kit } from "../src/build.ts";
import { guessLeft, items, type Item, type Plan } from "../src/guess.ts";
import { exampleOf, labelOf, used } from "../src/keys.ts";
import { areaOf, clamp, lift, partId, type ImagePart, type Part } from "../src/parts.ts";
import { gridStep, type Form, type FormSheet } from "../src/read.ts";
import { mainColor, recolor, type Orientation } from "../src/scratch.ts";
import { guessLook, type Column } from "../src/style.ts";
import { partName } from "./compose.ts";
import { check, color, field, h, icon, maybeColor, segRow, select, stepper } from "./dom.ts";
import { FONTS, keySelect, place, style, textPanel, type Ctx } from "./parts.ts";
import { postPart } from "./post.ts";
import { save } from "./save.ts";

export type Sample = "h1" | "h2" | "h3" | "table";
/** 選べるもの。部品か様式のマスの id、本文の見た目、ページ、取り込んだシート(sheet:番号)。なければ、テーマ全体 */
export type Pick = string | undefined;
export interface Result { kit: Kit; xlsx: Uint8Array; warnings: string[] }
/** 画面の様子と、直したあとにすること */
export interface Desk {
  readonly form: Form; readonly plan: Plan; readonly result: Result | undefined;
  readonly now: Pick; readonly comparing: boolean; readonly exporting: boolean;
  /** 差し込みのうち、画面で直したもの */
  readonly manual: Record<string, string | null>;
  /** 直した見本の原稿 */
  own: string | undefined;
  changed(redraw?: boolean): void;
  choose(id: Pick): void;
  /** 差し込みの見当を付け直す */
  again(): void;
  turn(to: Orientation): void;
  pageOn(page: "cover" | "frame" | "history" | "toc", on: boolean): void;
  remove(id: string): void;
  /** 様式の中の実例から、見た目を写す */
  copyLook(what: Sample): void;
  close(): void;
  pickImage(done: (data: Picture) => void): void;
  /** 部品を置けるシートと、その高さ */
  ground(sheet: number): { sheet: FormSheet; width: number; height: number };
}
export type Picture = { data: Uint8Array; ext: ImagePart["ext"]; width: number; height: number; name: string };
type Kids = Parameters<typeof h>[2][];
export const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

const part = (...kids: Kids): HTMLElement => h("div", {}, ...kids);
const head = (title: string, note?: string, ...kids: Kids): HTMLElement => h("div", { className: "head" }, h("div", { className: "title" }, h("h2", {}, title), ...kids), note && h("p", { className: "hint" }, note));
const fold = (name: string, title: string, note: string | undefined, ...kids: Kids): HTMLElement =>
  h("details", { "data-name": name }, h("summary", {}, h("span", {}, title, note && h("span", { className: "found" }, ` ${note}`))), ...kids);
const button = (label: string, onclick: () => void, className = ""): HTMLElement => h("button", { type: "button", className: `button ${className}`, onclick }, label);

/** 今の選び方に合う欄 */
export function panel(d: Desk): HTMLElement[] {
  if (d.exporting) return output(d);
  const { now } = d;
  if (!now) return whole(d);
  if (now.startsWith("sheet:")) return roles(d, Number(now.slice(6)));
  return ({ cover, frame, history, toc, body, table, h1: (x: Desk) => heading(x, 0), h2: (x: Desk) => heading(x, 1), h3: (x: Desk) => heading(x, 2) } as Record<string, (d: Desk) => HTMLElement[]>)[now]?.(d) ?? selected(d, now) ?? whole(d);
}

// ---- 部品と、取り込んだ様式のマス

export const itemOf = (d: { form: Form; plan: Plan }, id: string): Item | undefined => items(d.form, d.plan, Number(id.split("/")[0])).find((i) => i.id === id);
export const sheetOf = (plan: Plan, id: string): number => plan.parts.find((p) => p.id === id)?.sheet ?? Number(id.split("/")[0]);

function selected(d: Desk, id: string): HTMLElement[] | undefined {
  const { form, plan } = d, own = plan.parts.find((p) => p.id === id), item = own ? undefined : itemOf(d, id), part = own ?? (item && lift(form, plan, id));
  if (!part) return undefined;
  const g = d.ground(part.sheet), step = gridStep(g.sheet);
  const c: Ctx = {
    step, width: g.width, height: g.height,
    change: (redraw) => { if (item && !plan.parts.includes(part)) { plan.gone.push(item.id); plan.parts.push(part); d.choose(part.id); } d.changed(redraw); },
    pickImage: (p) => d.pickImage((data) => { p.height = (p.width * data.height) / data.width; p.data = data.data; p.ext = data.ext; Object.assign(p, clamp(p, g.width, g.height)); c.change(true); }),
  };
  const empty = part.kind === "image" || (part.kind === "text" && !part.text.trim());
  const order = (to: "push" | "unshift") => { plan.parts.splice(plan.parts.indexOf(part), 1); plan.parts[to](part); d.changed(true); };
  const note = item ? "様式にもとからあるマスです。動かすと、部品に変わります" : part.kind === "text" && used(part.text).length ? "文書ごとに変わる値が入ります" : undefined;
  return [
    h("div", { className: "head" }, [...head(partName(part), note).childNodes],
      d.result?.kit.lost.includes(part.id) && h("p", { className: "error" }, "ほかの文字と重なっているか、紙の外に出ているので、Excel に入りません。動かすか、小さくしてください"),
      h("div", { className: "row tight" }, button("複製", () => duplicate(d, part)),
        !item && empty && [button("前に出す", () => order("push")), button("後ろに送る", () => order("unshift"))],
        part.from && !item && button("取り込んだ形に戻す", () => { plan.parts.splice(plan.parts.indexOf(part), 1); plan.gone = plan.gone.filter((x) => x !== part.from); d.choose(part.from); d.changed(true); }),
        button("消す", () => d.remove(id)))),
    place(part, c),
    ...(item && item.picture === undefined ? [editor(d, item)] : part.kind === "text" ? textPanel(part, c) : []),
    ...style(part, c).filter((x) => x !== false),
  ];
}
/** 同じ部品を、すぐ下に置く */
export function duplicate(d: Desk, part: Part): void {
  const { from: _, ...rest } = structuredClone(part), g = d.ground(part.sheet), step = gridStep(g.sheet);
  const next = { ...rest, id: partId() } as Part;
  Object.assign(next, clamp({ ...next, x: next.x + step.x, y: next.y + next.height }, g.width, g.height));
  d.plan.parts.push(next); d.choose(next.id); d.changed(true);
}
function editor(d: Desk, item: Item): HTMLElement {
  const { plan } = d, text = plan.texts[item.id] ?? item.text;
  const input = h("textarea", { value: text, rows: Math.min(6, text.split("\n").length + 1), oninput: () => { setText(d, item, input.value); d.changed(); } });
  return part(h("h3", {}, "入れるもの"),
    h("p", { className: "hint" }, item.text ? `元の文字: ${item.text.replace(/\n/g, " / ")}` : "元は空のマスです", item.formula !== undefined && `（数式 =${item.formula}）`),
    keySelect(text, (key) => { if (item.text.trim() && !item.text.includes("\n") && !used(item.text).length) plan.samples[key] ||= item.text.trim(); setText(d, item, `{{${key}}}`); d.changed(true); }, () => { setText(d, item, used(item.text).length ? "" : item.text); d.changed(true); }),
    field("入る文字", input),
    h("p", { className: "hint" }, "「第{{version}}版」のように混ぜて書けます。項目の名前は自由に増やせます"),
    h("div", { className: "row tight" }, button("元の文字に戻す", () => { setText(d, item, item.text); d.changed(true); }), button("空にする", () => { setText(d, item, ""); d.changed(true); })));
}
/** 様式のマスに入れる文字を決める */
export function setText(d: Desk, item: Item, v: string): void {
  if (v === item.text) delete d.plan.texts[item.id]; else d.plan.texts[item.id] = v;
  d.manual[item.id] = v === item.text ? null : v;
}

// ---- テーマ全体

/** 基調の色の見本 */
const COLORS: [string, string][] = [["1F3864", "紺"], ["1F5FB0", "青"], ["17645A", "深い緑"], ["7A1F2B", "えんじ"], ["4B2E83", "紫"], ["8A4B14", "茶"], ["262626", "墨"]];

function whole(d: Desk): HTMLElement[] {
  const { form, plan } = d, { look, bars } = plan, keys = [...new Set(["title", ...placeholders(form, plan)])];
  const area = h("textarea", { id: "sample", spellcheck: false, value: d.own ?? d.result?.kit.sample ?? "", "aria-label": "見本の原稿", oninput: () => { d.own = area.value; d.changed(); } });
  return [
    head("テーマ全体", "どのページにも効く設定です。紙面や一覧で何かを選ぶと、ここがその設定に変わります"),
    ...(d.comparing ? differences(d) : []),
    part(h("h3", {}, "基調の色"),
      h("div", { className: "colors", role: "group", "aria-label": "基調の色の見本" }, COLORS.map(([c, name]) => { const b = h("button", { type: "button", "aria-label": name, title: name, "aria-pressed": String(mainColor(plan) === c), onclick: () => { recolor(plan, c); d.changed(true); } }); b.style.background = `#${c}`; return b; })),
      color("ほかの色", mainColor(plan), (v) => { recolor(plan, v); d.changed(true); }), h("p", { className: "hint" }, "章の見出しの色です。同じ系統の色も、表紙と一緒に変わります")),
    part(h("h3", {}, "フォント"), field("すべての文字", select([...new Set([look.font, ...FONTS])].map((f) => [f, f]), look.font, (v) => { look.font = v; d.changed(); }))),
    Boolean(plan.base) && part(h("h3", {}, "用紙"), segRow("向き", [["縦", "portrait"], ["横", "landscape"]] as const, form.sheets[0]!.orientation, (v) => { if (v !== form.sheets[0]!.orientation) d.turn(v); })),
    bars && fold("bars", "ヘッダーとフッター", undefined, h("p", { className: "hint" }, "印刷したときに、紙の上と下に出ます。この画面の紙面には出ません。{{title}} のような項目と、ページ番号の {{page}}、総ページ数の {{pages}} が使えます"),
      ([["header", "上"], ["footer", "下"]] as const).map(([bar, name]) => ([["left", "左"], ["center", "中央"], ["right", "右"]] as const).map(([at, where]) =>
        field(`${name}の${where}`, h("input", { value: bars[bar][at], className: "half", oninput: (e: Event) => { bars[bar][at] = (e.target as HTMLInputElement).value; d.changed(); } }), true)))),
    fold("values", "見本に入れる値", `${keys.length} 項目`, h("p", { className: "hint" }, "紙面で試すための値です。実際の文書では、Markdown の先頭（front matter）に書きます"), h("div", { className: "values" }, keys.flatMap((k) => [
      h("label", { htmlFor: `v-${k}` }, labelOf(k), h("small", {}, k)),
      h("input", { id: `v-${k}`, value: plan.samples[k] || exampleOf(k), oninput: (e: Event) => { plan.samples[k] = (e.target as HTMLInputElement).value; d.changed(); } }),
    ]))),
    fold("sample", "見本の原稿", d.own === undefined ? undefined : "直したもの", h("p", { className: "hint" }, "自分の文書に書き換えると、どう見えるかを試せます。Mermaid の図は、この画面では使えません。"), area,
      d.own !== undefined && h("button", { type: "button", className: "link", onclick: () => { d.own = undefined; d.changed(true); } }, "元の見本に戻す")),
    fold("keys", "動かし方とキー", undefined, h("dl", { className: "keys" }, ([
      ["紙面を動かす", "何もない所をドラッグ、ホイール、スペースキーを押しながらドラッグ"], ["拡大する", "Ctrl か ⌘ を押しながらホイール、指でつまむ"], ["部品を動かす", "ドラッグ、矢印キー（Shift で5マス）"], ["大きさを変える", "角か辺をドラッグ、Alt と矢印キー"],
      ["文字を直す", "ダブルクリック、Enter"], ["複製、消す", "Ctrl か ⌘ と D、Delete"], ["元に戻す", "Ctrl か ⌘ と Z"], ["選ぶのをやめる", "Esc"],
    ] as const).flatMap(([a, b]) => [h("dt", {}, a), h("dd", {}, b)]))),
  ].filter((x) => x !== false && x !== undefined) as HTMLElement[];
}
function differences(d: Desk): HTMLElement[] {
  const notes = [...(d.result?.kit.notes ?? []), ...(d.result?.warnings ?? [])];
  return [part(h("h3", {}, "元の様式と違うところ"), notes.length ? h("ul", { className: "notes" }, notes.map((n) => h("li", {}, n))) : h("p", { className: "hint" }, d.result ? "写せなかったものや、変えたところはありません" : "作り終えると、ここに出ます"),
    h("details", { "data-name": "always" }, h("summary", {}, h("span", {}, "いつも違うところ")), h("ul", { className: "notes" }, ["本文の中身は、見本の原稿です", "図形の影、角の丸み、グラフは写しません", "目次の段組みと、見出し番号の形は Masugrid の形になります", "数式は、差し込みか、元の値に置き換えます"].map((n) => h("li", {}, n)))))];
}

// ---- ページ

function cover(d: Desk): HTMLElement[] {
  const { form, plan } = d, sheet = plan.cover;
  if (sheet < 0) return off(d, "表紙", "文書の最初のページです。付けると、題や作成者を置けます", "cover");
  const area = areaOf(form, plan, sheet), auto = !plan.area[sheet];
  const set = (over: Partial<typeof area>) => { const first = !plan.area[sheet]; plan.area[sheet] = { ...areaOf(form, plan, sheet), ...over }; d.changed(first); };
  return [
    head("表紙", "文書の最初のページです。下の道具で、文字やロゴを置けます"),
    part(h("h3", {}, "印刷範囲"), h("p", { className: "hint" }, auto ? "紙の1ページ分に合わせてあります。中身が少なくても、下まで紙面を取ります" : "この大きさまで紙面を取り、1ページに収めて印刷します"),
      stepper("縦（行）", area.rows, [5, 300], (rows) => set({ rows })), stepper("横（列）", area.cols, [5, 150], (cols) => set({ cols })),
      !auto && h("div", { className: "row" }, button("1ページ分に戻す", () => { delete plan.area[sheet]; d.changed(true); }))),
  ];
}
const gaps = (d: Desk) => [
  stepper("左の空き（マス）", d.plan.left, [0, 20], (v) => { d.plan.left = v; d.changed(); }),
  stepper("右の空き（マス）", d.plan.right, [0, 20], (v) => { d.plan.right = v; d.changed(); }),
];
function frame(d: Desk): HTMLElement[] {
  const { form, plan } = d;
  if (plan.body < 0) return off(d, "ページ枠", "文書名や文書番号を、毎ページの上に枠で入れます。付けないときは、ヘッダーに小さく印刷します", "frame");
  const rows = form.sheets[plan.body]!.rowPx.length;
  return [
    head("ページ枠", "毎ページの上に付く部分です。1か所を直すと、どのページも同じように変わります"),
    part(h("h3", {}, "枠の大きさ"), plan.base ? stepper("高さ（行）", plan.frame, [1, 15], (v) => { plan.frame = v; d.changed(); }) : stepper("高さ（行）", plan.frame, [0, Math.min(40, rows - 1)], (v) => { plan.frame = v; d.again(); })),
  ];
}
/** 付けていないページ */
const off = (d: Desk, title: string, note: string, page: Parameters<Desk["pageOn"]>[0]): HTMLElement[] => [
  head(title, note), part(d.plan.base || page === "history" || page === "toc" ? h("div", { className: "row" }, button(`${title}を付ける`, () => d.pageOn(page, true), "primary")) : h("p", { className: "hint" }, `左の「元の様式」から、${title}に使うシートを選んでください`)),
];
const rename = (d: Desk, at: { label: string }) => part(h("h3", {}, "シートの名前"), h("input", { value: at.label, "aria-label": "シートの名前", onchange: (e: Event) => { const v = (e.target as HTMLInputElement).value.trim(); if (v) at.label = v; d.changed(true); } }));
function history(d: Desk): HTMLElement[] {
  const { history } = d.plan.look;
  if (!history.use) return off(d, "変更履歴", "いつ、誰が、どこを変えたかの表です。原稿に書いた履歴が入ります", "history");
  return [head("変更履歴", "いつ、誰が、どこを変えたかの表です。中身は原稿に書きます"), rename(d, history),
    part(h("h3", {}, "表"), stepper("行数（空の行も）", history.rows, [0, 60], (v) => { history.rows = v; d.changed(); }), columns(d), h("p", { className: "hint" }, "色と線は「表」の設定と同じです"), link(d, "table", "表の色と線を直す"))];
}
function toc(d: Desk): HTMLElement[] {
  const { toc } = d.plan.look;
  return toc.use ? [head("目次", "見出しから自動で作ります"), rename(d, toc)] : off(d, "目次", "見出しから自動で作る一覧です", "toc");
}
const link = (d: Desk, to: Pick, label: string) => h("button", { type: "button", className: "link", onclick: () => d.choose(to) }, label);

// ---- 本文の見た目

const LINES: [string, string][] = [["", "なし"], ["hair", "極細"], ["thin", "細い"], ["medium", "中くらい"], ["thick", "太い"], ["double", "二重"], ["dotted", "点線"]];
const line = (label: string, value: string | null, change: (v: string) => void, none = true) => field(label, select(none ? LINES : LINES.slice(1), value ?? "", change, { className: "half" }), true);
const from = (d: Desk, what: Sample) => !d.plan.base && part(h("p", { className: "hint" }, d.plan.look.found[what] ? "様式から読み取った見た目です" : "様式に見つからなかったので、仮の形です"), h("div", { className: "row tight" }, button("元の様式から写す", () => d.copyLook(what))));

function body(d: Desk): HTMLElement[] {
  const { look } = d.plan;
  return [head("本文の文字", "どのページの本文も、一緒に変わります"),
    part(h("h3", {}, "文字"), stepper("大きさ", look.size, [8, 14], (v) => { look.size = v; d.changed(); }, 0.5), color("色", look.color, (v) => { look.color = v; d.changed(); }), link(d, undefined, "フォントは「テーマ全体」で変えます")),
    ...(d.plan.body >= 0 ? [part(h("h3", {}, "本文の左右"), gaps(d))] : [])];
}
function heading(d: Desk, i: number): HTMLElement[] {
  const x = d.plan.look.headings[i]!, id = `h${i + 1}` as "h1" | "h2" | "h3", set = (over: Partial<typeof x>) => { Object.assign(x, over); d.changed(); };
  return [
    head(`見出し${i + 1}`, `原稿の ${"#".repeat(i + 1)} の行です。同じ段の見出しは、どのページも一緒に変わります`),
    from(d, id) || undefined,
    part(h("h3", {}, "文字"), stepper("大きさ", x.size, [6, 40], (v) => set({ size: v })), check("太字", x.bold, (v) => set({ bold: v })), color("色", x.color, (v) => set({ color: v }))),
    part(h("h3", {}, "大きさ"), stepper("高さ（行）", x.rows, [1, 5], (v) => set({ rows: v })), stepper("字下げ（マス）", x.indent, [0, 5], (v) => set({ indent: v }))),
    part(h("h3", {}, "塗りと線"), maybeColor("塗り", x.fill, (v) => set({ fill: v })), maybeColor("左の帯", x.barColor, (v) => set({ barColor: v })), line("下の線", x.line, (v) => set({ line: (v || null) as typeof x.line })), color("線の色", x.lineColor, (v) => set({ lineColor: v }))),
  ].filter((x) => x !== undefined);
}
function table(d: Desk): HTMLElement[] {
  const { table: t } = d.plan.look, set = (over: Partial<typeof t>) => { Object.assign(t, over); d.changed(); };
  return [
    head("表", "どの表も一緒に変わります。変更履歴の表も同じ見た目です"),
    from(d, "table") || undefined,
    part(h("h3", {}, "見出しの行"), maybeColor("塗り", t.headFill, (v) => set({ headFill: v })), color("文字の色", t.headColor, (v) => set({ headColor: v })), check("太字", t.headBold, (v) => set({ headBold: v })), check("中央にそろえる", t.headAlign === "center", (v) => set({ headAlign: v ? "center" : "column" }))),
    part(h("h3", {}, "線"), line("種類", t.line, (v) => set({ line: v as typeof t.line }), false), color("色", t.lineColor, (v) => set({ lineColor: v })), check("縦の線", t.sides, (v) => set({ sides: v }))),
  ].filter((x) => x !== undefined);
}
const FIELDS: [string, string][] = [["no", "通し番号"], ["version", "版"], ["date", "日付"], ["kind", "区分"], ["place", "箇所"], ["description", "内容"], ["reason", "理由"], ["author", "担当"], ["approver", "承認"], ["reviewer", "確認"]];
const STANDARD: Column[] = [["版", "version", 4], ["日付", "date", 5], ["担当", "author", 5], ["改訂内容", "description", 16]].map(([label, field, width]) => ({ label, field, width, align: "left" }) as Column);

function columns(d: Desk): HTMLElement {
  const { history } = d.plan.look, list = history.columns;
  if (!list) return h("div", {}, h("p", { className: "hint" }, "列は、版、日付、担当、改訂内容の4つです"), h("div", { className: "row tight" }, button("列を変える", () => { history.columns = structuredClone(STANDARD); d.changed(true); })));
  return h("div", {}, h("p", { className: "hint" }, "列の見出し、入れる値、幅（マス）の順です"), h("ul", { className: "columns" }, list.map((c, i) => {
    const free = FIELDS.some(([f]) => f === c.field) ? [] : [[c.field, c.field] as [string, string]];
    return h("li", {},
      h("input", { value: c.label, "aria-label": `${i + 1}列目の見出し`, oninput: (e: Event) => { c.label = (e.target as HTMLInputElement).value; d.changed(); } }),
      select([...FIELDS, ...free], c.field, (v) => { c.field = v; d.changed(); }, { "aria-label": `${i + 1}列目に入れる値` }),
      h("input", { type: "number", inputMode: "numeric", min: 1, max: 60, value: String(c.width ?? 4), "aria-label": `${i + 1}列目の幅`, oninput: (e: Event) => { const v = Math.round(Number((e.target as HTMLInputElement).value)); if (v >= 1 && v <= 100) { c.width = v; d.changed(); } } }),
      h("button", { type: "button", "aria-label": `${c.label}の列を消す`, disabled: list.length < 2, onclick: () => { list.splice(i, 1); d.changed(true); } }, "×"));
  })), h("div", { className: "row tight" }, button("列を足す", () => {
    const free = FIELDS.find(([f]) => !list.some((c) => c.field === f)) ?? [`column${list.length + 1}`, "列"];
    list.push({ label: free[1], field: free[0], width: 4, align: "left" });
    d.changed(true);
  })));
}

// ---- 取り込んだ様式のシート

function roles(d: Desk, sheet: number): HTMLElement[] {
  const { form, plan } = d, s = form.sheets[sheet];
  if (!s) return whole(d);
  const use = select([["cover", "表紙"], ["body", "ページ枠（毎ページの上に付く部分）"], ["", "使わない（見た目の手本だけ）"]], sheet === plan.cover ? "cover" : sheet === plan.body ? "body" : "", (v) => {
    if (plan.cover === sheet) plan.cover = -1;
    if (plan.body === sheet) { plan.body = -1; plan.frame = 0; }
    if (v === "cover") plan.cover = sheet;
    if (v === "body") { plan.body = sheet; plan.frame = s.titleRows || Math.min(3, s.rowPx.length); plan.left = guessLeft(s, plan.frame); plan.right = 1; }
    plan.look = { ...guessLook(form, plan.cover, plan.body, plan.frame) };
    d.again();
  });
  return [head(`元の様式「${s.name}」`, "取り込んだ Excel のシートです。ここでは直せません。できあがる側を直します"), part(h("h3", {}, "このシートの使い方"), field("使い道", use))];
}

// ---- 書き出す

/** 書き出すファイルの名前の、拡張子を除いたもの */
export const fileBase = (plan: Plan) => xlsxName(plan.name)?.replace(/\.xlsx$/, "") ?? "theme";

function output(d: Desk): HTMLElement[] {
  const { form, plan, result } = d, kit = result?.kit, base = fileBase(plan), sample = () => d.own ?? kit!.sample;
  const status = h("p", { className: "hint", role: "status" });
  const put = (label: string, className: string, file: () => [string, Uint8Array | string, string]) => h("button", { type: "button", className: `button ${className}`, disabled: !result, onclick: () => {
    const [name, data, type] = file();
    status.textContent = "";
    save(name, data, type).then(() => { status.textContent = `${name} を書き出しました`; }, (e: unknown) => { status.textContent = e instanceof Error && /[ぁ-ん]/.test(e.message) ? e.message : "保存しませんでした"; });
  } }, label);
  const close = h("button", { type: "button", className: "icon", "aria-label": "書き出しを閉じる", title: "閉じる", onclick: () => d.close() }, icon("close"));
  return [
    head("書き出す", `「${plan.name}」のテーマ一式です。名前は、左上で変えられます`, close),
    part(put("テーマ一式を保存（zip）", "download", () => [`${base}.zip`, zipSync({ [`${base}/theme.yaml`]: strToU8(kit!.theme), [`${base}/${TEMPLATE}`]: kit!.template, [`${base}/sample.md`]: strToU8(sample()) }, { mtime: new Date() }), "application/zip"]), status,
      h("p", { className: "hint" }, "theme.yaml は見た目の設定、template.xlsx は表紙とページ枠、sample.md は見本の原稿です。1つずつでも保存できます"),
      h("div", { className: "files" },
        put("theme.yaml", "", () => ["theme.yaml", kit!.theme, "application/yaml"]), put(TEMPLATE, "", () => [TEMPLATE, kit!.template, XLSX]),
        put("sample.md", "", () => ["sample.md", sample(), "text/markdown"]), put("変換した Excel", "", () => [`${base}-sample.xlsx`, result!.xlsx, XLSX]))),
    part(h("h3", {}, "使い方"), h("p", { className: "hint" }, "プレイグラウンドで、原稿と一緒に theme.yaml と template.xlsx を選びます。コマンドでは、次のように使います。"),
      h("pre", { className: "code", tabIndex: 0 }, `masugrid spec.md --theme ${/[\s&;|<>()$`"'\\]/.test(base) ? `"${base}/theme.yaml"` : `${base}/theme.yaml`}`),
      plan.look.history.use && (plan.look.history.columns || plan.look.history.rows > 0) && h("p", { className: "hint" }, "変更履歴の列や行数を変えたテーマは、npm の 0.2.0 ではまだ使えません。その次の版から使えます。")),
    ...((kit?.notes.length ?? 0) > 0 ? [part(h("h3", {}, "気を付けるところ"), h("ul", { className: "notes" }, kit!.notes.map((n) => h("li", {}, n))))] : []),
    part(postPart(form, plan, kit)),
    fold("yaml", "theme.yaml の中身", undefined, h("pre", { className: "code", tabIndex: 0 }, kit?.theme ?? "")),
  ];
}
