// 右の欄。選んでいるものの、直せるところを並べる。
import { strToU8, zipSync } from "fflate";
import { xlsxName } from "../masugrid/web/filename.ts";
import { placeholders, TEMPLATE, type Kit } from "../src/build.ts";
import type { Mode } from "../src/bands.ts";
import { guessLeft, hasOriginal, items, type Item, type Plan } from "../src/guess.ts";
import { exampleOf, labelOf, used } from "../src/keys.ts";
import { areaOf, clamp, lift, partId, type ImagePart, type Part, type TextPart } from "../src/parts.ts";
import { gridStep, type Form, type FormSheet } from "../src/read.ts";
import { nameOf, onVersion, pictures } from "../src/manuscript.ts";
import { mainColor, recolor, type Orientation, type Start } from "../src/scratch.ts";
import { designOf, DESIGNS, labelFor, looksOf, places, setDesign, writeToc, dropSection, type Design } from "../src/sections.ts";
import { guessLook, type Column } from "../src/style.ts";
import { partName } from "./compose.ts";
import { band, bandFor, bandRow, sides } from "./bands.ts";
import { assets } from "./assets.ts";
import { adding, designs, moves, section } from "./sections.ts";
import { check, color, field, h, icon, maybeColor, segRow, select, stepper } from "./dom.ts";
import { FONTS, keySelect, place, style, textPanel, type Ctx } from "./parts.ts";
import { openPost } from "./post.ts";
import { save } from "./save.ts";
import { alignRow, many } from "./many.ts";
import { sample, sampleOf, template } from "./template.ts";

export type Sample = "h1" | "h2" | "h3" | "table";
/** 選べるもの。パーツか様式のセルの id、デフォルトの見た目、セクション(section:名前)とその見た目(look:項目:名前)、インポートしたシート(sheet:番号)。なければ、テーマ全体 */
export type Pick = string | undefined;
/** xlsx は、図を描いている途中と、描けない図があるときは undefined。broken は、図にできない理由 */
export interface Result { kit: Kit; xlsx: Uint8Array | undefined; warnings: string[]; broken: string[] }
export type Aside = "export" | "assets" | "sections" | "yaml" | "template" | "sample";
/** 画面の様子と、直したあとにすること */
export interface Desk {
  readonly form: Form; readonly plan: Plan; readonly result: Result | undefined;
  readonly now: Pick; readonly comparing: boolean;
  /** 選んでいるパーツ。1つなら1つだけ。様式にもとからあるものは、写し */
  readonly chosen: readonly Part[];
  /** 選んでいるものを、直せるパーツにして返す */
  take(): Part[];
  group(on: boolean): void; copy(): void; stack(to: "front" | "back"): void; removeAll(): void; spread(axis: "x" | "y"): void;
  /** マス目ペイントをしている途中か */
  readonly painting: boolean; paint(): void;
  /** 右の欄に、選んでいるものの代わりに出しているもの */
  readonly aside: Aside | undefined;
  /** 変数のうち、画面で直したもの */
  readonly manual: Record<string, string | null>;
  /** 投稿のモーダルで書いた、ギャラリーでの表示名 */
  readonly post: { name?: string; whole?: boolean };
  /** 書いた原稿。なければ、テーマから作った見本を見せている */
  readonly own: string | undefined;
  /** 仕様書として作っているか。テーマだけを作るときは false */
  readonly doc: boolean;
  /** 左上に出す名前と、エクスポートするファイルの名前（拡張子なし） */
  readonly name: string; readonly base: string;
  /** 原稿の画像 */
  readonly images: Record<string, Uint8Array>;
  /** いま見せている原稿と、別の .md を開く前の原稿 */
  readonly text: string; readonly former: string | undefined;
  /** 画像を選んで、一覧に足す。原稿には書き込まない */
  addPictures(): void;
  /** 一覧の画像を、原稿のカーソルの所に書き込む */
  insertPicture(name: string): void;
  /** 選んだファイルに差し替える。まだない画像なら、その名前で足す */
  swapPicture(name: string): void;
  dropPictures(names: string[]): void;
  /** 同じ名前のセクションが並ぶとき、そのうちの何番目を選んでいるか */
  readonly place: number;
  choosePlace(name: string, at: number): void;
  /** 原稿を入れ替える。said は知らせる文。to は、そのあとに選ぶセクション */
  edit(md: string, said: string | undefined, to?: { name: string; at: number; line?: number }): void;
  /** 原稿のその行を見せる */
  toLine(line: number): void;
  /** いまの内容で作り終えた Excel を待つ。作れなければ、理由を投げる */
  finished(): Promise<Result>;
  /** 原稿の欄を出す。what は、そのスタイルで出している所へ動かすとき */
  toText(what?: Sample | "body", name?: string): void;
  /** その見出しや表を、いまの原稿で使っているか */
  shows(what: Sample | "body", name?: string): boolean;
  /** 文書情報の欄を出す */
  toInfo(): void;
  /** 同じ見た目で、別の仕様書を書き始める */
  another(): void;
  /** テーマの見本を、作ったままの内容に戻す */
  reset(): void;
  /** テーマの一覧と、選んだテーマに替えること */
  looks(side: Orientation, note: boolean, go: (s: Start, made: { form: Form; plan: Plan }) => void): Promise<HTMLElement[]>;
  wear(s: Start, made: { form: Form; plan: Plan }): void;
  changed(redraw?: boolean): void;
  /** 中身は変えずに、右の欄だけを作り直す */
  changedView(): void;
  choose(id: Pick): void;
  /** 変数の見当を付け直す */
  again(): void;
  turn(to: Orientation): void;
  /** アセットの欄で、いま見ている画像 */
  readonly asset: string | undefined;
  /** セクションのヘッダーフッターを、継承、個別、なしに切り替える */
  band(name: string, mode: Mode): void;
  bandFrame(name: string, on: boolean): void;
  pageOn(page: "cover" | "frame" | "history" | "toc", on: boolean): void;
  remove(id: string): void;
  /** 様式の中の実例から、見た目を写す */
  copyLook(what: Sample): void;
  close(): void;
  /** template.xlsx の、そのシートを見せる */
  showRaw(sheet: number): void;
  pickImage(done: (data: Picture) => void): void;
  /** パーツを置けるシートと、その高さ */
  ground(sheet: number): { sheet: FormSheet; width: number; height: number };
}
export type Picture = { data: Uint8Array; ext: ImagePart["ext"]; width: number; height: number; name: string };
type Kids = Parameters<typeof h>[2][];
export const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

export const part = (...kids: Kids): HTMLElement => h("div", {}, ...kids);
export const head = (title: string, note?: string, ...kids: Kids): HTMLElement => h("div", { className: "head" }, h("div", { className: "title" }, h("h2", {}, title), ...kids), note && h("p", { className: "hint" }, note));
/** あまり使わない項目。使っているときは、open で開いておく */
export const fold = (name: string, title: string, note: string | undefined, ...kids: Kids): HTMLElement =>
  h("details", { "data-name": name }, h("summary", {}, h("span", {}, title, note && h("span", { className: "found" }, ` ${note}`))), ...kids);
export const button = (label: string, onclick: () => void, className = ""): HTMLElement => h("button", { type: "button", className: `button ${className}`, onclick }, label);

/** 今の選び方に合う欄 */
export function panel(d: Desk): HTMLElement[] {
  if (d.aside === "yaml") return []; // 別の欄を、同じ所に出している
  if (d.aside === "template") return template(d);
  if (d.aside === "sample") return sample(d);
  if (d.aside) return d.aside === "export" ? output(d) : d.aside === "sections" ? adding(d) : assets(d);
  const { now } = d;
  if (!now) return whole(d);
  if (now.startsWith("sheet:")) return roles(d, Number(now.slice(6)));
  if (now.startsWith("bars:")) return bandFor(d, now.slice(5));
  if (now.startsWith("section:")) return section(d, now.slice(8));
  const own = /^look:(\w+):([^]*)$/.exec(now), design = { body, table, titles, h1: (x: Desk, n?: string) => heading(x, 0, n), h2: (x: Desk, n?: string) => heading(x, 1, n), h3: (x: Desk, n?: string) => heading(x, 2, n) } as Record<string, (d: Desk, name?: string) => HTMLElement[]>;
  if (own) return design[own[1]!]!(d, own[2]);
  return ({ cover, frame: band, history, toc, default: normal, ...design } as Record<string, (d: Desk) => HTMLElement[]>)[now]?.(d) ?? (d.chosen.length > 1 ? many(d, d.chosen) : selected(d, now)) ?? whole(d);
}

// ---- パーツと、インポートした様式のセル

export const itemOf = (d: { form: Form; plan: Plan }, id: string): Item | undefined => items(d.form, d.plan, Number(id.split("/")[0])).find((i) => i.id === id);
export const sheetOf = (plan: Plan, id: string): number => plan.parts.find((p) => p.id === id)?.sheet ?? Number(id.split("/")[0]);

function selected(d: Desk, id: string): HTMLElement[] | undefined {
  const { form, plan } = d, own = plan.parts.find((p) => p.id === id), item = own ? undefined : itemOf(d, id), part = own ?? (item && lift(form, plan, id));
  if (!part) return undefined;
  const g = d.ground(part.sheet), step = gridStep(g.sheet);
  const c: Ctx = {
    step, width: g.width, height: g.height,
    change: (redraw) => { if (item && !plan.parts.includes(part)) { plan.gone.push(item.id); plan.parts.push(part); d.choose(part.id); } d.changed(redraw); },
    paint: { on: d.painting, toggle: () => d.paint() },
    pickImage: (p) => d.pickImage((data) => { p.height = (p.width * data.height) / data.width; p.data = data.data; p.ext = data.ext; Object.assign(p, clamp(p, g.width, g.height)); c.change(true); }),
  };
  const empty = part.kind === "image" || (part.kind === "text" && !part.text.trim());
  const shape = !item && part.kind === "text" && !part.text.trim() && !part.label; // 四角や線。文字の欄は後ろへ
  const note = item ? "様式のセルです。動かすと、パーツに変わります" : part.kind === "text" && used(part.text).length ? "文書ごとに変わる値が入ります" : undefined;
  return [
    h("div", { className: "head" }, [...head(partName(part), note).childNodes],
      d.result?.kit.lost.includes(part.id) && h("p", { className: "error" }, "ほかのテキストと重なっているか、用紙からはみ出しているので、Excel に出力できません。移動するか、サイズを小さくしてください"),
      h("div", { className: "row tight" }, button("複製", () => d.copy()),
        !item && empty && [button("最前面へ移動", () => d.stack("front")), button("最背面へ移動", () => d.stack("back"))],
        part.from && !item && button("インポート時の状態に戻す", () => { plan.parts.splice(plan.parts.indexOf(part), 1); plan.gone = plan.gone.filter((x) => x !== part.from); d.choose(part.from); d.changed(true); }),
        button("削除", () => d.remove(id)))),
    place(part, c, alignRow(d, [part])),
    ...(item && item.picture === undefined ? [editor(d, item)] : part.kind === "text" && !part.paint && !shape ? textPanel(part, c) : []),
    ...style(part, c).filter((x) => x !== false),
    ...(shape && !part.paint ? [fold("words", "テキスト", "なし", ...textPanel(part, c))] : []),
  ];
}
/** ページ全体の塗り */
function back(d: Desk, sheet: number): HTMLElement {
  const old = d.plan.parts.find((p): p is TextPart => p.kind === "text" && p.sheet === sheet && Boolean(p.back));
  return maybeColor("背景色", old?.fill ?? null, (v) => {
    if (!v) d.plan.parts = d.plan.parts.filter((p) => p !== old);
    else if (old) old.fill = v;
    else d.plan.parts.unshift({ kind: "text", id: partId(), sheet, x: 0, y: 0, width: 20, height: 20, text: "", font: {}, h: "left", v: "center", fill: v, border: {}, back: true });
    d.changed(true);
  });
}
function editor(d: Desk, item: Item): HTMLElement {
  const { plan } = d, text = plan.texts[item.id] ?? item.text;
  const input = h("textarea", { value: text, rows: Math.min(6, text.split("\n").length + 1), oninput: () => { setText(d, item, input.value); d.changed(); } });
  return part(h("h3", {}, "内容"),
    h("p", { className: "hint" }, item.text ? `元のテキスト: ${item.text.replace(/\n/g, " / ")}` : "元は空のセルです", item.formula !== undefined && `（数式 =${item.formula}）`),
    keySelect(text, (key) => { if (item.text.trim() && !item.text.includes("\n") && !used(item.text).length) plan.samples[key] ||= item.text.trim(); setText(d, item, `{{${key}}}`); d.changed(true); }, () => { setText(d, item, used(item.text).length ? "" : item.text); d.changed(true); }),
    field("テキスト", input),
    h("p", { className: "hint" }, "「第{{version}}版」のようにテキストと変数を組み合わせられます。変数は自由に増やせます"),
    h("div", { className: "row tight" }, button("元のテキストに戻す", () => { setText(d, item, item.text); d.changed(true); }), button("空にする", () => { setText(d, item, ""); d.changed(true); })));
}
/** 様式のセルに入れる文字を決める */
export function setText(d: Desk, item: Item, v: string): void {
  if (v === item.text) delete d.plan.texts[item.id]; else d.plan.texts[item.id] = v;
  d.manual[item.id] = v === item.text ? null : v;
}

// ---- テーマ全体

/** テーマカラーのサンプル */
const COLORS: [string, string][] = [["1F3864", "紺"], ["1F5FB0", "青"], ["17645A", "深い緑"], ["7A1F2B", "えんじ"], ["4B2E83", "紫"], ["8A4B14", "茶"], ["262626", "墨"]];

function whole(d: Desk): HTMLElement[] {
  const { form, plan } = d, { look } = plan, keys = [...new Set(["title", ...placeholders(form, plan)])];
  return [
    head("テーマ全体", "すべてのページに反映されます。キャンバスやレイヤーで選択すると、そのプロパティに切り替わります"),
    ...(d.comparing ? differences(d) : []),
    d.doc && themes(d),
    part(h("h3", {}, "テーマカラー"),
      h("div", { className: "colors", role: "group", "aria-label": "テーマカラーのプリセット" }, COLORS.map(([c, name]) => { const b = h("button", { type: "button", "aria-label": name, title: name, "aria-pressed": String(mainColor(plan) === c), onclick: () => { recolor(plan, c); d.changed(true); } }); b.style.background = `#${c}`; return b; })),
      color("カスタムカラー", mainColor(plan), (v) => { recolor(plan, v); d.changed(true); }), h("p", { className: "hint" }, "章の見出しの色です。同じ系統の色も、表紙と一緒に変わります")),
    part(h("h3", {}, "フォント"), field("すべてのテキスト", select([...new Set([look.font, ...FONTS])].map((f) => [f, f]), look.font, (v) => { look.font = v; d.changed(); }))),
    Boolean(plan.base) && part(h("h3", {}, "用紙"), segRow("向き", [["縦", "portrait"], ["横", "landscape"]] as const, form.sheets[0]!.orientation, (v) => { if (v !== form.sheets[0]!.orientation) d.turn(v); })),
    d.own !== undefined ? part(h("h3", {}, "文書情報"), h("p", { className: "hint" }, "題名、作成者、文書番号などです。表紙やヘッダーフッターに入ります"), h("div", { className: "row tight" }, button("文書情報を編集", () => d.toInfo()))) : fold("values", "変数のサンプル値", `${keys.length} 個`, h("p", { className: "hint" }, "プレビュー用の値です。実際の文書では、Markdown の front matter に書きます"), h("div", { className: "values" }, keys.flatMap((k) => [
      h("label", { htmlFor: `v-${k}` }, labelOf(k), h("small", {}, k)),
      h("input", { id: `v-${k}`, value: plan.samples[k] || exampleOf(k), oninput: (e: Event) => { plan.samples[k] = (e.target as HTMLInputElement).value; d.changed(); } }),
    ]))),
    !d.doc && part(h("h3", {}, "原稿"), h("p", { className: "hint" }, d.own === undefined ? "プレビューには、テーマから作ったサンプルを使っています。自分の文書に書き換えて試せます" : "プレビューに使う原稿を、編集しています"),
      h("div", { className: "row tight" }, button("原稿を編集", () => d.toText()), d.own !== undefined && button("元のサンプルに戻す", () => d.reset()))),
    fold("keys", "操作とショートカット", undefined, h("dl", { className: "keys" }, ([
      ["キャンバスを移動", "何もない所をドラッグ、ホイール、スペースキーを押しながらドラッグ"], ["ズーム", "Ctrl か ⌘ を押しながらホイール、ピンチ"], ["パーツを移動", "ドラッグ、矢印キー（Shift で5セル）"], ["サイズを変更", "角か辺をドラッグ、Alt と矢印キー"],
      ["テキストを編集", "ダブルクリック、Enter"], ["複数選択", "Shift を押しながらクリックかドラッグ、Ctrl か ⌘ と A"], ["パーツの名前を変更", "左の一覧でダブルクリック、F2"], ["グループ化、解除", "Ctrl か ⌘ と G、Shift も押すと解除"], ["複製、削除", "Ctrl か ⌘ と D、Delete"], ["元に戻す", "Ctrl か ⌘ と Z"], ["選択を解除", "Esc"],
    ] as const).flatMap(([a, b]) => [h("dt", {}, a), h("dd", {}, b)]))),
  ].filter((x) => x !== false && x !== undefined) as HTMLElement[];
}
/** テーマを選び直す欄。一覧は、開いたときに1度だけ作る */
const shelves = new Map<Orientation, HTMLElement>();
function themes(d: Desk): HTMLElement {
  const side = d.form.sheets[0]?.orientation ?? "portrait";
  let list = shelves.get(side);
  if (!list) shelves.set(side, list = h("ul", { className: "looks" }));
  const shelf = list, box = fold("themes", "テーマを変更", undefined, h("p", { className: "hint" }, "原稿はそのままで、見た目だけが変わります。色やパーツの編集も、選んだテーマのものになります"), shelf);
  box.addEventListener("toggle", () => { if ((box as HTMLDetailsElement).open && !shelf.childElementCount) void d.looks(side, false, (s, made) => d.wear(s, made)).then((items) => shelf.replaceChildren(...items)); });
  return box;
}
function differences(d: Desk): HTMLElement[] {
  const notes = [...(d.result?.kit.notes ?? []), ...(d.result?.warnings ?? [])];
  return [part(h("h3", {}, "元の様式との差分"), notes.length ? h("ul", { className: "notes" }, notes.map((n) => h("li", {}, n))) : h("p", { className: "hint" }, d.result ? "差分はありません" : "変換が終わると、ここに表示します"),
    h("details", { "data-name": "always" }, h("summary", {}, h("span", {}, "常に差分になるもの")), h("ul", { className: "notes" }, ["本文は、原稿の内容です", "図形の影、角の丸み、グラフはインポートしません", "目次の段組みと、見出し番号の形式は Masugrid のものになります", "数式は、変数か元の値に置き換えます"].map((n) => h("li", {}, n)))))];
}

// ---- ページ

function cover(d: Desk): HTMLElement[] {
  const { form, plan } = d, sheet = plan.cover;
  if (sheet < 0) return off(d, "表紙", "文書の最初のページです。追加すると、題名や作成者を配置できます", "cover");
  const area = areaOf(form, plan, sheet), auto = !plan.area[sheet];
  const set = (over: Partial<typeof area>) => { const first = !plan.area[sheet]; plan.area[sheet] = { ...areaOf(form, plan, sheet), ...over }; d.changed(first); };
  return [
    h("div", { className: "head" }, h("div", { className: "title" }, h("h2", {}, "表紙")), h("p", { className: "hint" }, "文書の最初のページです。下のツールバーから、テキストやロゴを追加できます"), h("p", { className: "hint" }, "原稿には書かず、文書情報から自動で作ります。", h("code", {}, "cover"), " は予約語です")),
    part(h("h3", {}, "印刷範囲"), h("p", { className: "hint" }, auto ? "用紙の1ページ分に合わせています。内容が少なくても、ページの下端までが範囲です" : "この範囲を、1ページに収めて印刷します"),
      stepper("縦（行）", area.rows, [5, 300], (rows) => set({ rows })), stepper("横（列）", area.cols, [5, 150], (cols) => set({ cols })),
      !auto && h("div", { className: "row" }, button("1ページ分に戻す", () => { delete plan.area[sheet]; d.changed(true); }))),
    part(h("h3", {}, "背景"), back(d, sheet)),
    bandRow(d, "cover"),
    info(d, "題名や作成者は、原稿の文書情報から入ります"),
  ];
}
const info = (d: Desk, note: string) => part(...(d.own === undefined ? [] : [h("h3", {}, "文書情報"), h("p", { className: "hint" }, note), h("div", { className: "row tight" }, button("文書情報を編集", () => d.toInfo()))]));
/** 選んだ所を、原稿で開く */
const write = (d: Desk, what: Sample | "body", name?: string) => !d.shows(what, name) ? h("p", { className: "hint" }, name === undefined ? "いまの原稿では、まだ使っていません" : "このセクションでは、まだ使っていません") : h("button", { type: "button", className: "link", onclick: () => d.toText(what, name) }, "原稿のこの場所を編集");
const gaps = (d: Desk) => [
  stepper("左の余白（セル）", d.plan.left, [0, 20], (v) => { d.plan.left = v; d.changed(); }),
  stepper("右の余白（セル）", d.plan.right, [0, 20], (v) => { d.plan.right = v; d.changed(); }),
];
/** 付けていないページ */
const off = (d: Desk, title: string, note: string, page: Parameters<Desk["pageOn"]>[0]): HTMLElement[] => [
  head(title, note), part(d.plan.base || page === "history" || page === "toc" ? h("div", { className: "row" }, button(`${title}を追加`, () => d.pageOn(page, true), "primary")) : h("p", { className: "hint" }, hasOriginal(d.plan) ? `左の「元の様式」から、${title}に使うシートを選んでください` : `開いたテーマに${title}が含まれていないため、追加できません`)),
];
const rename = (d: Desk, at: { label: string }) => part(h("h3", {}, "シート名"), h("input", { value: at.label, "aria-label": "シート名", onchange: (e: Event) => { const v = (e.target as HTMLInputElement).value.trim(); if (v) at.label = v; d.changed(true); } }));
/** 予約語のページの見出し。原稿での書き方も添える */
const reservedHead = (title: string, note: string, tag: string) => h("div", { className: "head" }, h("div", { className: "title" }, h("h2", {}, title)), h("p", { className: "hint" }, note), h("p", { className: "hint" }, h("code", {}, tag), " は予約語です"));
const written = (d: Desk, name: string) => places(d.text).find((p) => p.name === name);
function history(d: Desk): HTMLElement[] {
  const { history } = d.plan.look, here = written(d, "revisions");
  if (!history.use) return off(d, "変更履歴", "いつ、誰が、どこを変えたかの表です。原稿に書いた履歴を出力します", "history");
  return [reservedHead("変更履歴", "いつ、誰が、どこを変えたかの表です。内容は原稿の表で、「文書情報」の欄でも編集できます", '<section class="revisions">'), info(d, "変更履歴の行は、文書情報で追加します"),
    ...(here && d.own !== undefined ? [moves(d, here, "場所")] : []), bandRow(d, "revisions"), designs(d, "revisions"), rename(d, history),
    part(h("h3", {}, "表の列"), stepper("行数（空行を含む）", history.rows, [0, 60], (v) => { history.rows = v; d.changed(); }), columns(d))];
}
function toc(d: Desk): HTMLElement[] {
  const { toc } = d.plan.look, here = written(d, "toc");
  if (!toc.use) return off(d, "目次", "見出しから自動生成する一覧です", "toc");
  return [reservedHead("目次", here ? "見出しから自動生成します。場所は、原稿に書いた所です" : "見出しから自動生成します。原稿に書かなくても、最初の章の前に付きます", '<section class="toc">'),
    ...(d.own === undefined ? [] : here ? [moves(d, here, "場所"), part(h("div", { className: "row tight" }, button("自動の場所に戻す", () => d.edit(dropSection(d.text, here), "目次を自動の場所に戻しました", { name: "toc", at: 0 }))))]
      : [part(h("h3", {}, "場所"), h("p", { className: "hint" }, "場所を変えたり、文章を足したりするときは、原稿に挿入します"), h("div", { className: "row tight" }, button("原稿に挿入", () => { const made = writeToc(d.text); d.edit(made.md, "目次を原稿に挿入しました", { name: "toc", at: 0, line: made.line }); })))]),
    bandRow(d, "toc"), designs(d, "toc"), rename(d, toc)];
}
export const link = (d: Desk, to: Pick, label: string) => h("button", { type: "button", className: "link", onclick: () => d.choose(to) }, label);

// ---- 見出しや表の見た目。セクションの名前があれば、そのセクションだけを変える

const LINES: [string, string][] = [["", "なし"], ["hair", "極細"], ["thin", "細い"], ["medium", "中くらい"], ["thick", "太い"], ["double", "二重"], ["dotted", "点線"]];
const line = (label: string, value: string | null, change: (v: string) => void, none = true) => field(label, select(none ? LINES : LINES.slice(1), value ?? "", change, { className: "half" }), true);
const from = (d: Desk, what: Sample) => hasOriginal(d.plan) && part(h("p", { className: "hint" }, d.plan.look.found[what] ? "様式から検出したスタイルです" : "様式から検出できなかったので、仮のスタイルです"), h("div", { className: "row tight" }, button("元の様式からスタイルをコピー", () => d.copyLook(what))));

const labelOfSection = (d: Desk, name: string) => (name === "toc" ? d.plan.look.toc.label : name === "revisions" ? "変更履歴" : labelFor(name, places(d.text), looksOf(d.plan)[name]));
/** いまの値と、書き込む先。セクションでは、変えた項目だけを書く */
function dress<T extends object>(d: Desk, what: Design, base: T, name: string | undefined, note: string): { x: T; set: (over: Partial<T>) => void; top: HTMLElement } {
  if (name === undefined) return { x: base, set: (over) => { Object.assign(base, over); d.changed(); }, top: head(DESIGNS[what], note) };
  const looks = looksOf(d.plan), look = looks[name] ??= {}, label = labelOfSection(d, name), owner = name === "toc" ? "toc" : name === "revisions" ? "history" : `section:${name}`;
  const reset = h("div", { className: "row tight", hidden: !designOf(look, what) }, button("デフォルトに戻す", () => { setDesign(look, what); d.changed(true); }));
  return {
    x: { ...base, ...designOf(look, what) }, set: (over) => { setDesign(look, what, over as Record<string, unknown>); reset.hidden = false; d.changed(); },
    top: h("div", { className: "head" }, h("button", { type: "button", className: "link up", onclick: () => d.choose(owner) }, `‹ ${label}`), h("div", { className: "title" }, h("h2", {}, DESIGNS[what])), h("p", { className: "hint" }, `「${label}」だけに反映されます。変えていない項目は、デフォルトと同じです`), reset),
  };
}
function normal(d: Desk): HTMLElement[] {
  return [head("デフォルト", "どのセクションにも入れていない章に使います。セクションで変えていない項目も、ここと同じになります"), bandRow(d), designs(d), ...(d.plan.body >= 0 ? [part(h("h3", {}, "余白"), gaps(d)), sides(d, d.plan.body)] : [])];
}
function body(d: Desk, name?: string): HTMLElement[] {
  const { look } = d.plan, base: { size: number; color: string; font?: string } = name === undefined ? look : { size: look.size, color: look.color };
  const { x, set, top } = dress(d, "body", base, name, "すべてのセクションのもとになる、文章と表の中の文字です");
  return [top, ...(name === "toc" || name === "revisions" ? [] : [part(write(d, "body", name))]),
    part(h("h3", {}, "テキスト"), name !== undefined && field("フォント", select([["", "デフォルトと同じ"], ...[...new Set([x.font, ...FONTS])].filter((f) => f !== undefined).map((f): [string, string] => [f, f])], x.font ?? "", (v) => set({ font: v || undefined } as Partial<typeof x>))),
      stepper("サイズ", x.size, [8, 14], (v) => set({ size: v }), 0.5), color("色", x.color, (v) => set({ color: v })), name === undefined && link(d, undefined, "フォントは「テーマ全体」で変更します"))];
}
function titles(d: Desk, name?: string): HTMLElement[] {
  const { x, set, top } = dress(d, "titles", d.plan.look.titles, name, "変更履歴と目次の、ページの題です");
  return [top, part(h("h3", {}, "テキスト"), stepper("サイズ", x.size, [8, 40], (v) => set({ size: v })), color("色", x.color, (v) => set({ color: v })), segRow("位置", [["左", "left"], ["中央", "center"]] as const, x.align, (v) => set({ align: v })))];
}
function heading(d: Desk, i: number, name?: string): HTMLElement[] {
  const id = `h${i + 1}` as "h1" | "h2" | "h3", { x, set, top } = dress(d, id, d.plan.look.headings[i]!, name, `原稿の ${"#".repeat(i + 1)} の行です。セクションで変えていない見出しすべてに反映されます`);
  return [
    top,
    part(write(d, id, name)),
    (name === undefined && from(d, id)) || undefined,
    part(h("h3", {}, "テキスト"), stepper("サイズ", x.size, [6, 40], (v) => set({ size: v })), check("太字", x.bold, (v) => set({ bold: v })), color("色", x.color, (v) => set({ color: v }))),
    part(h("h3", {}, "サイズ"), stepper("高さ（行）", x.rows, [1, 5], (v) => set({ rows: v })), stepper("インデント（セル）", x.indent, [0, 5], (v) => set({ indent: v }))),
    part(h("h3", {}, "塗りと線"), maybeColor("塗り", x.fill, (v) => set({ fill: v })), maybeColor("左の帯", x.barColor, (v) => set({ barColor: v })), line("下の線", x.line, (v) => set({ line: (v || null) as typeof x.line })), color("線の色", x.lineColor, (v) => set({ lineColor: v }))),
  ].filter((x) => x !== undefined);
}
function table(d: Desk, name?: string): HTMLElement[] {
  const { x: t, set, top } = dress(d, "table", d.plan.look.table, name, "セクションで変えていない、すべての表に反映されます");
  return [
    top,
    name === "revisions" ? undefined : part(write(d, "table", name)),
    (name === undefined && from(d, "table")) || undefined,
    part(h("h3", {}, "見出し行"), maybeColor("塗り", t.headFill, (v) => set({ headFill: v })), color("テキストの色", t.headColor, (v) => set({ headColor: v })), check("太字", t.headBold, (v) => set({ headBold: v })), check("中央揃え", t.headAlign === "center", (v) => set({ headAlign: v ? "center" : "column" }))),
    part(h("h3", {}, "線"), line("種類", t.line, (v) => set({ line: v as typeof t.line }), false), color("色", t.lineColor, (v) => set({ lineColor: v })), check("縦の線", t.sides, (v) => set({ sides: v }))),
  ].filter((x) => x !== undefined);
}
const FIELDS: [string, string][] = [["no", "通し番号"], ["version", "版"], ["date", "日付"], ["kind", "区分"], ["place", "箇所"], ["description", "内容"], ["reason", "理由"], ["author", "担当"], ["approver", "承認"], ["reviewer", "確認"]];
/** 列を決めていないテーマの、変更履歴の列 */
export const STANDARD: Column[] = [["版", "version", 4], ["日付", "date", 5], ["担当", "author", 5], ["改訂内容", "description", 16]].map(([label, field, width]) => ({ label, field, width, align: "left" }) as Column);

function columns(d: Desk): HTMLElement {
  const { history } = d.plan.look, list = history.columns;
  if (!list) return h("div", {}, h("p", { className: "hint" }, "列は、版、日付、担当、改訂内容の4つです"), h("div", { className: "row tight" }, button("列を編集", () => { history.columns = structuredClone(STANDARD); d.changed(true); })));
  return h("div", {}, h("p", { className: "hint" }, "列の見出し、変数、幅（セル）の順です"), h("ul", { className: "columns" }, list.map((c, i) => {
    const free = FIELDS.some(([f]) => f === c.field) ? [] : [[c.field, c.field] as [string, string]];
    return h("li", {},
      h("input", { value: c.label, "aria-label": `${i + 1}列目の見出し`, oninput: (e: Event) => { c.label = (e.target as HTMLInputElement).value; d.changed(); } }),
      select([...FIELDS, ...free], c.field, (v) => { c.field = v; d.changed(); }, { "aria-label": `${i + 1}列目の変数` }),
      h("input", { type: "number", inputMode: "numeric", min: 1, max: 60, value: String(c.width ?? 4), "aria-label": `${i + 1}列目の幅`, oninput: (e: Event) => { const v = Math.round(Number((e.target as HTMLInputElement).value)); if (v >= 1 && v <= 100) { c.width = v; d.changed(); } } }),
      h("button", { type: "button", "aria-label": `${c.label}の列を削除`, disabled: list.length < 2, onclick: () => { list.splice(i, 1); d.changed(true); } }, "×"));
  })), h("div", { className: "row tight" }, button("列を追加", () => {
    const free = FIELDS.find(([f]) => !list.some((c) => c.field === f)) ?? [`column${list.length + 1}`, "列"];
    list.push({ label: free[1], field: free[0], width: 4, align: "left" });
    d.changed(true);
  })));
}

// ---- インポートした様式のシート

function roles(d: Desk, sheet: number): HTMLElement[] {
  const { form, plan } = d, s = form.sheets[sheet];
  if (!s) return whole(d);
  const use = select([["cover", "表紙"], ["body", "ヘッダーフッターの枠（各ページの上部）"], ["", "使わない（スタイルの参照元だけ）"]], sheet === plan.cover ? "cover" : sheet === plan.body ? "body" : "", (v) => {
    if (plan.cover === sheet) plan.cover = -1;
    if (plan.body === sheet) { plan.body = -1; plan.frame = 0; }
    if (v === "cover") plan.cover = sheet;
    if (v === "body") { plan.body = sheet; plan.frame = s.titleRows || Math.min(3, s.rowPx.length); plan.left = guessLeft(s, plan.frame); plan.right = 1; }
    plan.look = { ...guessLook(form, plan.cover, plan.body, plan.frame) };
    d.again();
  });
  return [head(`元の様式「${s.name}」`, "インポートした Excel のシートです。ここでは編集できません。出力側を編集してください"), part(h("h3", {}, "このシートの用途"), field("用途", use))];
}

// ---- エクスポートする

/** エクスポートするファイルの名前の、拡張子を除いたもの */
export const fileBase = (name: string, spare = "theme") => xlsxName(name)?.replace(/\.xlsx$/, "") ?? spare;
/** 原稿と画像。画像があれば、原稿に書いた場所に置いて zip にまとめる */
function bundle(base: string, text: string, images: Record<string, Uint8Array>): [string, Uint8Array | string, string] {
  const files: Record<string, Uint8Array> = {};
  for (const path of pictures(text)) {
    const data = images[nameOf(path)], at = path.replace(/^\.\//, "");
    if (data) files[`${base}/${/^[/\\]|^[a-z]+:|(?:^|[/\\])\.\.(?:[/\\]|$)/i.test(at) ? `images/${nameOf(path)}` : at}`] = data;
  }
  if (!Object.keys(files).length) return [`${base}.md`, text, "text/markdown"];
  return [`${base}.zip`, zipSync({ [`${base}/${base}.md`]: strToU8(text), ...files }, { mtime: new Date() }), "application/zip"];
}

function output(d: Desk): HTMLElement[] {
  const { form, plan, result } = d, kit = result?.kit, base = fileBase(plan.name);
  const put = (label: string, className: string, status: HTMLElement, file: () => Promise<[string, Uint8Array | string, string]> | [string, Uint8Array | string, string], ready = Boolean(result)) => h("button", { type: "button", className: `button ${className}`, disabled: !ready, onclick: async (e: Event) => {
    const self = e.currentTarget as HTMLButtonElement;
    status.className = "hint"; status.textContent = "";
    self.disabled = true;
    const slow = setTimeout(() => { status.textContent = "作成しています…"; }, 300);
    try {
      const [name, data, type] = await file();
      clearTimeout(slow);
      await save(name, data, type);
      status.textContent = `${name} をエクスポートしました`;
    } catch (e) {
      const why = e instanceof Error && /[ぁ-んァ-ヶ]/.test(e.message) ? e.message : "";
      if (why) status.className = "error"; else console.warn(e);
      status.textContent = why || "保存しませんでした";
    } finally { clearTimeout(slow); self.disabled = false; }
  } }, label);
  const told = () => h("p", { className: "hint", role: "status" }), one = told(), two = told();
  const close = h("button", { type: "button", className: "icon", "aria-label": "エクスポートを閉じる", title: "閉じる", onclick: () => d.close() }, icon("close"));
  const excel = (main: boolean) => put("Excel をエクスポート", main ? "download" : "", main ? one : two, async () => [`${main ? d.base : `${base}-sample`}.xlsx`, (await d.finished()).xlsx!, XLSX], true);
  const files = h("div", { className: "files" },
    put("theme.yaml", "", two, () => ["theme.yaml", kit!.theme, "application/yaml"]), put(TEMPLATE, "", two, () => [TEMPLATE, kit!.template, XLSX]), put("sample.md", "", two, () => ["sample.md", sampleOf(d), "text/markdown"]));
  const zip = (main: boolean) => put("テーマをエクスポート（zip）", main ? "download" : "", two, () => [`${base}.zip`, zipSync({ [`${base}/theme.yaml`]: strToU8(kit!.theme), [`${base}/${TEMPLATE}`]: kit!.template, [`${base}/sample.md`]: strToU8(sampleOf(d)) }, { mtime: new Date() }), "application/zip"]);
  const cautions = [...(d.result?.warnings ?? []).filter(onVersion), ...(kit?.notes ?? [])];
  const notes = cautions.length > 0 && part(h("h3", {}, "注意点"), h("ul", { className: "notes" }, cautions.map((n) => h("li", {}, n))));
  const post = [h("p", { className: "hint" }, "このテーマを、ギャラリーに投稿して公開できます。GitHub アカウントが必要です。"),
    h("div", { className: "row" }, h("button", { type: "button", className: "button", id: "post-open", disabled: !kit, "aria-haspopup": "dialog", onclick: () => openPost(form, plan, kit!, d.post) }, "ギャラリーに投稿"))];
  const usage = [h("p", { className: "hint" }, "プレイグラウンドで、原稿と一緒に theme.yaml と template.xlsx を選びます。CLI では、次のように使います。"),
    h("pre", { className: "code", tabIndex: 0 }, `masugrid spec.md --theme ${/[\s&;|<>()$`"'\\]/.test(base) ? `"${base}/theme.yaml"` : `${base}/theme.yaml`}`),
    plan.look.history.use && (plan.look.history.columns || plan.look.history.rows > 0) && h("p", { className: "hint" }, "変更履歴の列や行数を変えたテーマは、npm の 0.3.0 以上で使えます。")];
  const yaml = h("pre", { className: "code", tabIndex: 0 }, kit?.theme ?? "");
  if (d.doc) return [
    head("エクスポート", `「${d.name}」を、いまの原稿と見た目で出力します`, close),
    part(excel(true), one, h("div", { className: "row tight" }, put(Object.keys(d.images).some((k) => pictures(d.own ?? "").some((p) => nameOf(p) === k)) ? "原稿と画像をエクスポート（zip）" : "原稿をエクスポート（.md）", "", one, () => bundle(d.base, d.own ?? "", d.images)))),
    ...(notes ? [notes] : []),
    fold("theme-out", "テーマをエクスポート", undefined, h("p", { className: "hint" }, "この見た目を、CLI で使ったり、人に渡したりできます。同封する sample.md はサンプルで、この仕様書の内容は入りません。表紙やヘッダーフッターに直接書いたテキストは入ります。"),
      field("テーマ名", h("input", { value: plan.name, onchange: (e: Event) => { const v = (e.target as HTMLInputElement).value.trim(); if (v) plan.name = v; d.changed(true); } })),
      h("div", { className: "row" }, zip(false)), two, files, h("h3", { className: "later" }, "使い方"), ...usage),
    fold("post-out", "テーマギャラリーに投稿", undefined, ...post),
    fold("yaml", "theme.yaml のプレビュー", undefined, yaml),
  ];
  return [
    head("エクスポート", `「${plan.name}」のテーマです。テーマ名は、左上で変更できます`, close),
    part(zip(true), two,
      h("p", { className: "hint" }, `theme.yaml はスタイルの設定、template.xlsx は表紙とヘッダーフッターの枠、sample.md はサンプル原稿です。個別にもエクスポートできます。zip は、左上のメニューの「ファイルを開く」で開くと、もう一度編集できます${d.own === undefined ? "" : "。sample.md には、いまの原稿がそのまま入ります。テーマを人に渡すときは、内容を確認してください"}`), files),
    part(h("h3", {}, "Excel"), h("p", { className: "hint" }, "いまプレビューしている内容を、Excel にします。"), h("div", { className: "row tight" }, excel(false), button("このテーマで仕様書を書く", () => d.another()))),
    part(h("h3", {}, "使い方"), ...usage),
    ...(notes ? [notes] : []),
    part(h("h3", {}, "テーマギャラリー"), ...post),
    fold("yaml", "theme.yaml のプレビュー", undefined, yaml),
  ];
}
