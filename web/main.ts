// 画面。決めごと(Plan)を直すたびに、テーマ一式を作り直し、サンプル原稿を Masugrid で変換して見せる。
// 左に一覧、中央にキャンバス、右に設定を置き、どのページもこの1つの画面で直す。
import "../masugrid/web/zod.ts"; // いちばん先に読み込む
import { strToU8 } from "fflate";
import { convert, SpecError, type DiagramSource, type TemplateSheet, type Theme } from "../masugrid/src/index.ts";
import { readSheets } from "../masugrid/web/preview.ts";
import { build, placeholders, TEMPLATE } from "../src/build.ts";
import { blocks, guess, guessTexts, hasOriginal, items, type Item, type Plan } from "../src/guess.ts";
import { sound, toFile, type Draft } from "../src/draft.ts";
import { unpack, type Handoff } from "../src/handoff.ts";
import { exampleOf, KEYS, labelOf, used } from "../src/keys.ts";
import { framed, freeSpot, lift, partId, skipIds, snapper, clamp, type Box, type Part } from "../src/parts.ts";
import { gridStep, readForm, starts, sum, type Form, type FormSheet, type Range } from "../src/read.ts";
import { openZip } from "../src/reopen.ts";
import { frameParts, scratch, stampPart, STARTS, turn, type Orientation, type Start } from "../src/scratch.ts";
import { headingLook, rowAt, tableLook } from "../src/style.ts";
import { board, rulers, type Grid } from "./canvas.ts";
import { compose, partName, type Composed } from "./compose.ts";
import { h, icon, seg, toggle, type Icon } from "./dom.ts";
import { onPage, paper } from "./draw.ts";
import { dragging, nudged, overlay } from "./editor.ts";
import { figures, hasImages, imageBox, type Taken } from "./figures.ts";
import { takeHandoff } from "./handoff.ts";
import * as keep from "./keep.ts";
import { duplicate, fileBase, itemOf, panel, setText, sheetOf, type Desk, type Pick as Picked, type Picture, type Result, type Sample } from "./panels.ts";
import { readImage } from "./parts.ts";
import { regions, type Region, type Zone } from "./regions.ts";
import { save } from "./save.ts";
import example from "../examples/form.xlsx";
import corporate from "../themes/corporate-blue.yaml";
import formal from "../themes/formal.yaml";
import minimal from "../themes/minimal.yaml";
import modern from "../themes/modern.yaml";

const $ = (id: string) => document.getElementById(id)!;
type Adding = "text" | "key" | "image" | "stamps" | "box" | "line";
/** 変換した Excel の、キャンバスに出す分。作り直しに失敗したときは、前のものを見せ続ける */
interface Shown { sheets: { sheet: TemplateSheet; kind: "history" | "toc" | "body"; zones: Region[] }[]; cover?: TemplateSheet }

let form: Form, plan: Plan;
let now: Picked; // 選んでいるもの
let anchor = ""; // 同じ見た目のものが並ぶとき、そのうちの押したところ
let tool: Adding | undefined; // これから置くパーツ
let pick: Sample | undefined; // 様式から見た目を選んでいる途中
let comparing = false, compared = false, exporting = false; // compared は、参照元を選ぶ前に比較していたか
let sheetOpen: "list" | "side" | undefined; // 狭い画面で、下に出している欄
let manual: Record<string, string | null> = {}; // 画面で直した変数。見当を付け直しても残す。null は元の文字のまま
let own: string | undefined; // 直したサンプル原稿
let result: Result | undefined, shown: Shown | undefined;
let error = "", source = "", arrive = false;
let post: { name?: string } = {}; // 投稿のモーダルで書いた、ギャラリーでの表示名
const narrow = matchMedia("(max-width: 860px), (max-height: 480px)");
/** ドラフトのファイルに残す、前の版と同じ形の場所 */
const PLACE = () => ({ step: "cover", sheet: Math.max(0, plan.cover >= 0 ? plan.cover : plan.body) });

// ---- 入口

const YAML: Record<string, string> = { "corporate-blue": corporate, formal, minimal, modern };
const starts_ = STARTS.map((s): Start => ({ ...s, yaml: YAML[s.id] }));
let side: Orientation = "portrait";

function drawHome(): void {
  void drawKept();
  drawStarts();
}
function drawStarts(): void {
  $("side-of").replaceChildren(h("span", {}, "用紙"), seg("用紙の向き", [["縦", "portrait"], ["横", "landscape"]] as const, side, (v) => { side = v; drawStarts(); }));
  void Promise.all(starts_.map(async (s) => {
    const { form, plan } = await scratch(s, side), view = compose(form, plan, 0);
    view.el.classList.remove("sheet-grid");
    const thumb = h("span", { className: "thumb", "aria-hidden": "true" }, view.el);
    thumb.style.aspectRatio = `${view.width} / ${view.height}`;
    new ResizeObserver(() => { view.el.style.transform = `scale(${thumb.clientWidth / view.width})`; }).observe(thumb);
    return h("li", {}, h("button", { type: "button", onclick: () => void begin(s) }, thumb, h("strong", {}, s.name), h("small", {}, s.note)));
  })).then((list) => $("starts").replaceChildren(...list));
}
function go(work: boolean): void {
  $("home").hidden = work; $("work").hidden = !work;
  document.body.classList.toggle("is-work", work);
  if (!work) { drawHome(); scrollTo(0, 0); return; }
  draw();
  if (arrive) first(); // 初めて開いたときは、最初のページを見せる
}
async function begin(s: Start): Promise<void> {
  const next = await scratch(s, side);
  await flush();
  ({ form, plan } = next);
  source = s.id === "blank" ? "白紙から新規作成しました" : `${s.name} をもとに新規作成しました`;
  start();
}
/** 新しい様式か、新しい出発点で始める。at は、ドラフトの続きのときだけ渡す */
function start(at?: Pick<Draft, "manual" | "own">, entry?: keep.Entry): void {
  clearTimeout(timer); count++; // 前のものを作り直している途中なら、捨てる
  charts.forget();
  manual = at?.manual ?? {}; own = at?.own; post = {}; now = pick = tool = result = shown = undefined; error = "";
  comparing = exporting = false; arrive = true; sheetOpen = undefined; onSide = "";
  undo.length = redo.length = 0; last = snap();
  kept = { id: entry?.id ?? keep.newId(), entry, form: entry && form, state: entry ? "saved" : "fresh" };
  drawState();
  go(true);
  void make();
}
/** 前の版で保存したドラフトの説明を、いまの言葉にそろえる */
const told = (s: string) => s.replace(/を取り込みました$/, "をインポートしました").replace(/^見本の様式/, "サンプル様式").replace(/^白紙から作っています$/, "白紙から新規作成しました").replace(/をもとに作っています$/, "をもとに新規作成しました");
/** ドラフトの続きを開く。開けなければ、今の画面のまま理由を返す */
async function resume(draft: Draft, entry?: keep.Entry): Promise<string | undefined> {
  await flush();
  const before = { form, plan };
  try {
    ({ form, plan } = draft);
    skipIds(plan.parts);
    build(form, plan); compose(form, plan, draft.sheet); // 壊れたファイルなら、ここで止まる
  } catch (e) {
    console.error(e);
    ({ form, plan } = before);
    return "データを読み込めません";
  }
  source = told(draft.source);
  start(draft, entry);
  return undefined;
}

/** 開けなかった理由などを、入口では押したボタンの近くに、編集画面ではキャンバスの上に出す */
let quiet = 0;
const say = (text: string, at = "refused", time = 8000) => {
  for (const id of ["file", "refused", "file-refused"]) $(id).textContent = id === ($("work").hidden ? at : "file") ? text : "";
  clearTimeout(quiet);
  quiet = setTimeout(() => { $("file").textContent = ""; }, time) as unknown as number;
};
/** プレイグラウンドから引き継いだ原稿とテーマで、新しいドラフトを始める。ほかのドラフトには触れない */
async function receive(given: Handoff | "missing"): Promise<void> {
  const fail = async (why: string) => { drawStarts(); await drawKept(); $("gone").textContent = `プレイグラウンドの原稿を引き継げませんでした。${why}`; };
  if (given === "missing") return fail("プレイグラウンドのリンクを、同じタブで開いてください");
  let notes: string[];
  try { ({ form, plan, notes } = await unpack(given, starts_)); } catch (e) { console.error(e); return fail("プレイグラウンドに戻って、ほかのテーマを選んでください"); }
  source = `プレイグラウンドの原稿と「${given.name}」から始めました`;
  const own = given.text.trim() ? given.text : undefined;
  start({ manual: {}, own });
  if (own && hasImages(own)) notes.push("原稿の画像は、Studio では枠だけになります");
  say([own ? "プレイグラウンドの原稿を引き継ぎました" : "", ...notes].filter(Boolean).join("。"), "file", notes.length ? 20_000 : 8000);
}
async function open(name: string, data: Uint8Array): Promise<void> {
  let next: Form, first: Plan;
  try {
    next = readForm(data);
    if (!next.sheets.some((s) => s.cells.size || s.shapes.length)) throw new SpecError("テキストの入ったシートがありません");
    first = guess(next, name);
  } catch (e) {
    if (!(e instanceof SpecError)) console.error(e);
    say(`${name} を開けません。${e instanceof SpecError ? e.message : "パスワードの付いた Excel や、古い .xls ではないか確かめてください"}`);
    return;
  }
  say("");
  await flush();
  form = next; plan = first;
  source = data === SAMPLE ? "サンプル様式（架空の会社）をインポートしました" : `${name}.xlsx をインポートしました`;
  start();
}
const SAMPLE = example as unknown as Uint8Array;

async function pickFile(file: File | undefined, at?: string): Promise<void> {
  if (!file) return;
  if (/\.zip$/i.test(file.name)) {
    let draft: Draft;
    try { draft = await openZip(new Uint8Array(await file.arrayBuffer()), starts_); } catch (e) {
      if (!(e instanceof SpecError)) console.error(e);
      return say(`${file.name} を開けません。${e instanceof SpecError ? e.message : "ファイルが壊れています"}`, at);
    }
    const why = await resume(draft);
    return say(why ? `${file.name} を開けません。${why}` : plan.more ? "元の様式はエクスポートに含まれないため、比較はできません。ほかは編集できます" : "", at);
  }
  if (!/\.xls[xm]$/i.test(file.name)) return say(`${file.name} は開けません。.xlsx か、Studio で保存した .zip を選んでください`, at);
  await open(file.name.replace(/\.xls[xm]$/i, ""), new Uint8Array(await file.arrayBuffer()));
}

// ---- ドラフトを残す

/** 今のドラフト。form は、もう保存してある様式。fresh はまだ直していない、lost は保存できていない */
let kept: { id: string; entry?: keep.Entry; form?: Form; state: "fresh" | "saved" | "lost"; why?: string; apart?: boolean } | undefined;
let dirty = false, wait = 0, jobs = 0, writing: Promise<void> = Promise.resolve();

/** 直したあとに呼ぶ。続けて直している間も、少しずつ書く */
function keepSoon(): void {
  dirty = true;
  wait ||= setTimeout(() => void flush(), 400) as unknown as number;
}
/** 書いていない分があれば、いま書く。閉じる前、入口に戻る前、ほかのものを開く前にも呼ぶ */
function flush(): Promise<void> {
  clearTimeout(wait); wait = 0;
  const k = kept;
  if (!dirty || !k) return writing;
  dirty = false; jobs++;
  const s = last, draft: Draft = { ...s, source, ...PLACE() };
  return writing = writing.then(async () => {
    try {
      const { entry, apart } = await keep.put(k.id, draft, k.entry?.mark, k.form === s.form);
      Object.assign(k, { id: entry.id, entry, form: s.form, state: "saved", apart: k.apart || apart });
    } catch (e) {
      const full = e instanceof DOMException && e.name === "QuotaExceededError";
      if (!full) console.warn(e);
      Object.assign(k, { state: "lost", why: full ? "ストレージの空き容量が足りません" : "このブラウザーでは保存できません" });
      if (k === kept) dirty = true;
    }
    jobs--;
    if (k === kept) drawState();
  });
}
const when = (at: number) => {
  const d = new Date(at), today = d.toDateString() === new Date().toDateString();
  return `${today ? "今日" : d.toLocaleDateString("ja-JP", { year: d.getFullYear() === new Date().getFullYear() ? undefined : "numeric", month: "long", day: "numeric" })} ${d.toLocaleTimeString("ja-JP", { hour: "numeric", minute: "2-digit" })}`;
};
/** 名前の下の、保存の様子。短く書き、くわしくは重ねたときに出す */
function drawState(): void {
  const k = kept!, box = $("state"), lost = k.state === "lost";
  const full = lost ? `ドラフトを自動保存できていません。${k.why}。閉じる前に、メニューからファイルに保存してください`
    : k.state === "fresh" ? "編集すると、ドラフトをこのブラウザーに自動保存します" : `${k.apart ? "別のタブでも編集していたので、別のドラフトに分けました。" : ""}このブラウザーに保存しました（${when(k.entry!.at)}）`;
  box.className = lost ? "is-lost" : "";
  box.title = full;
  box.textContent = lost ? "保存できていません" : k.state === "fresh" ? "編集すると自動保存します" : k.apart ? "別のドラフトに保存しました" : "保存しました";
  box.append(h("span", { className: "sr" }, `。${full}`));
  if (lost) box.setAttribute("role", "alert"); else box.removeAttribute("role"); // 保存のたびに読み上げない
}
async function saveDraft(): Promise<void> {
  const name = `${fileBase(plan)}-draft.zip`, mine = last;
  try {
    await save(name, toFile({ ...last, source, ...PLACE() }), "application/zip");
    if (kept?.state === "lost" && mine === last) dirty = false; // ファイルに残したので、閉じるときに止めない
    say(`${name} を保存しました`);
  } catch (e) { say(e instanceof Error && /[ぁ-ん]/.test(e.message) ? e.message : "保存しませんでした"); }
}

let drawing = 0;
/** 入口の、ドラフトの一覧。asking は、消してよいかを聞いているもの */
async function drawKept(asking?: string): Promise<void> {
  const turn = ++drawing;
  await flush();
  let list: keep.Entry[] = [], off = false;
  try { list = await keep.list(); } catch { off = true; }
  if (turn !== drawing) return; // 待つ間に、もう一度描き始めた
  const box = $("again"), here = Boolean(kept) && !list.some((e) => e.id === kept!.id); // 開いたが、保存していないもの
  const tell = async (text: string) => { await drawKept(); $("gone").textContent = text; $("gone").focus(); };
  const remove = (e: keep.Entry) => keep.drop(e.id).then(() => { if (kept?.id === e.id) forget(); return tell(`「${e.name}」を削除しました`); }, () => tell("削除できませんでした。ページを再読み込みしてください"));
  const ask = async (e: keep.Entry, on: boolean) => { await drawKept(on ? e.id : undefined); document.getElementById(`${on ? "drop" : "ask"}-${e.id}`)?.focus(); };
  const row = (e: keep.Entry) => {
    const late = kept?.id === e.id && kept.state === "lost" ? "。最後の編集は保存できていません" : "";
    return h("li", {}, h("div", {}, h("strong", {}, e.name), h("small", {}, `${told(e.source)}。${when(e.at)}に保存${late}`)),
      asking === e.id ? h("div", { className: "row", role: "group", "aria-label": `「${e.name}」を削除` }, h("span", {}, "削除すると元に戻せません"),
        h("button", { type: "button", className: "button danger", id: `drop-${e.id}`, onclick: () => void remove(e) }, "削除"),
        h("button", { type: "button", className: "button", onclick: () => void ask(e, false) }, "キャンセル"))
      : h("div", { className: "row" }, h("button", { type: "button", className: "button primary", "aria-label": `「${e.name}」を開く`, onclick: () => void carryOn(e).then((why) => why ? tell(why) : undefined) }, "開く"),
        h("button", { type: "button", className: "button", id: `ask-${e.id}`, "aria-label": `「${e.name}」を削除`, onclick: () => void ask(e, true) }, "削除")));
  };
  const open = here && h("li", {}, h("div", {}, h("strong", {}, plan.name), h("small", {}, `${source}。${kept!.state === "fresh" ? "まだ編集していません" : "保存できていません。新規作成すると失われます"}`)),
    h("div", { className: "row" }, h("button", { type: "button", className: "button primary", onclick: () => go(true) }, "ドラフトに戻る")));
  box.hidden = !list.length && !here;
  box.replaceChildren(h("h2", {}, "ドラフト"), h("ul", {}, open, list.map(row)));
  $("gone").textContent = "";
  $("keep-off").hidden = !off;
}
function forget(): void {
  clearTimeout(timer); clearTimeout(wait); count++; wait = 0;
  dirty = false; kept = undefined; undo.length = redo.length = 0; result = undefined; charts.forget();
  form = { sheets: [] }; // インポートした様式を、メモリーにも残さない
}
async function carryOn(e: keep.Entry): Promise<string | undefined> {
  if (kept?.entry?.mark === e.mark) { go(true); return undefined; } // このタブで開いたまま
  try {
    const found = await keep.load(e.id);
    if (!found) return `「${e.name}」は、もう削除されています`;
    const why = sound(found.draft) ? await resume(found.draft, found.entry) : "データを読み込めません";
    return why && `「${e.name}」を開けません。${why}`;
  } catch (x) { console.error(x); return `「${e.name}」を読み込めませんでした。ページを再読み込みしてください`; }
}

// ---- 元に戻す

interface Snap { form: Form; plan: Plan; manual: typeof manual; own: string | undefined }
/** 画像の中身は写さずに、決めごとを写す */
const copy = <T>(v: T): T => (v instanceof Uint8Array || typeof v !== "object" || v === null ? v : Array.isArray(v) ? v.map(copy) as T : Object.fromEntries(Object.entries(v).map(([k, x]) => [k, copy(x)])) as T);
const snap = (): Snap => ({ form, plan: copy(plan), manual: { ...manual }, own });
const undo: Snap[] = [], redo: Snap[] = [];
let last: Snap, recorded = 0;
/** 直す前の形を覚える。続けて直している間は、1回にまとめる */
function record(alone: boolean): void {
  const t = Date.now();
  if (alone || t - recorded > 700) { undo.push(last); if (undo.length > 100) undo.shift(); }
  recorded = t; last = snap(); redo.length = 0;
}
function back(from: Snap[], to: Snap[]): void {
  const s = from.pop();
  if (!s) return;
  to.push(last); last = s; recorded = 0;
  ({ form, own } = s); plan = copy(s.plan); manual = { ...s.manual };
  if (/^p\d/.test(now ?? "") && !plan.parts.some((p) => p.id === now)) now = undefined;
  draw(); later();
}

// ---- 作り直す

let timer = 0, count = 0;
/** 直したあとに呼ぶ。redraw を付けると、右の欄も作り直す。続けて直している間は待つ */
function changed(redraw = false): void {
  record(redraw);
  if (redraw) draw(); else { drawCanvas(); drawTree(); drawTools(); }
  later();
}
function later(): void {
  keepSoon();
  clearTimeout(timer);
  timer = setTimeout(() => void make(), 250) as unknown as number;
}
const charts = figures();
const QUICK = 150; // この時間(ms)で描ける図なら、描き終わりを待って一度に見せる
/** 変換して見せる。図を描くのに時間がかかるときは、先にほかの部分を見せ、描き終わったらもう一度変換する */
async function make(): Promise<void> {
  const mine = ++count, live = () => mine === count;
  let drawn: Promise<void> | undefined, figs = undefined as Taken | undefined;
  const ask = async (sources: DiagramSource[], theme: Theme["mermaid"]): Promise<Taken> => {
    drawn ??= charts.draw(sources, theme, live);
    await Promise.race([drawn, new Promise((r) => setTimeout(r, QUICK))]);
    return charts.take(sources, theme);
  };
  do {
    await (figs && drawn);
    if (!live()) return;
    figs = undefined;
    try {
      const kit = build(form, plan), { history, toc } = plan.look, covered = plan.cover >= 0, skip = plan.body >= 0 ? plan.frame : 0;
      const warnings: string[] = [], text = own ?? kit.sample, box: { figs?: Taken } = {};
      const xlsx = await convert(text, {
        theme: "theme.yaml", onWarning: (m) => warnings.push(m),
        loadFile: async (path) => {
          if (path.endsWith("theme.yaml")) return strToU8(kit.theme);
          if (path.endsWith(TEMPLATE)) return kit.template;
          return imageBox(path);
        },
        renderDiagrams: async (sources, theme) => { box.figs = await ask(sources, theme); return box.figs.diagrams; },
      });
      if (!live()) return;
      figs = box.figs;
      const sheets = readSheets(xlsx), cover = covered ? sheets.shift() : undefined;
      const kinds = sheets.map((s) => (history.use && s.name === history.label ? "history" : toc.use && s.name === toc.label ? "toc" : "body"));
      const found = regions(sheets.filter((_, i) => kinds[i] === "body"), text, skip);
      result = { kit, xlsx: figs?.waiting || figs?.broken.length ? undefined : xlsx, warnings, broken: figs?.broken ?? [] };
      shown = { cover, sheets: sheets.map((s, i) => ({ sheet: onPage(s), kind: kinds[i]!, zones: kinds[i] === "body" ? found.shift()! : [] })) };
      error = "";
    } catch (e) {
      if (!live()) return;
      if (!(e instanceof Error) || e.name === "TypeError") console.error(e);
      result = figs = undefined;
      error = e instanceof Error ? e.message : String(e);
    }
    drawCanvas(); drawTree(); drawTrouble();
    const at = document.activeElement;
    if (!(at && $("side").contains(at) && /^(INPUT|TEXTAREA|SELECT)$/.test(at.tagName))) drawSide(); // 書いている途中の欄は作り直さない
    if (arrive) { arrive = false; first(); }
  } while (figs?.waiting);
}

// ---- キャンバスを並べる

interface Card {
  key: string; title: string; pick: Picked; box: Box; el: HTMLElement;
  sheet: Pick<FormSheet, "colPx" | "rowPx">;
  /** パーツを置けるところ。high は、置ける高さ */
  edit?: { view: Composed; index: number; high: number };
  zones: Region[];
  /** 比較する相手の、元の様式のシート */
  before?: number;
}
let cards: Card[] = [], onSide = "";
const GAP = 88;
const papers = new WeakMap<object, HTMLElement>();
function paperOf(s: TemplateSheet | FormSheet): HTMLElement {
  let el = papers.get(s);
  if (!el) papers.set(s, el = paper(onPage(s)));
  return el;
}
const NAMES: Record<Zone, string> = { h1: "見出し1", h2: "見出し2", h3: "見出し3", table: "表", body: "本文" };
const isZone = (id: Picked): id is Zone => id !== undefined && id in NAMES;

const world = $("world"), canvas = $("canvas");
const desk = board(canvas, world, {
  view: () => { drawRulers(); drawZoom(); },
  blocked: (e) => {
    if (tool) return true;
    const t = e.target as Element, spot = t.closest(".spot");
    return Boolean(t.closest("textarea") || (spot && (e.pointerType === "mouse" || spot.classList.contains("is-now"))));
  },
}, () => (narrow.matches ? { left: 0, top: 0, bottom: 0 } : { left: 24, top: 22, bottom: 76 }));

function makeCards(): Card[] {
  const out: Card[] = [], look = plan.look;
  const add = (c: Omit<Card, "box" | "zones"> & { zones?: Region[]; height?: number }) => out.push({ zones: [], ...c, box: { x: 0, y: 0, width: sum(c.sheet.colPx), height: c.height ?? sum(c.sheet.rowPx) } });
  if (plan.cover >= 0) { const view = compose(form, plan, plan.cover); add({ key: "cover", title: "表紙", pick: "cover", el: view.el, sheet: view.sheet, edit: { view, index: plan.cover, high: view.height }, before: plan.cover }); }
  const list = (shown?.sheets ?? []).filter((s) => (s.kind === "history" ? look.history.use : s.kind === "toc" ? look.toc.use : true));
  const body = list.find((s) => s.kind === "body");
  let frame: Card["edit"];
  if (plan.body >= 0) { const view = compose(form, plan, plan.body); frame = { view, index: plan.body, high: starts(view.sheet.rowPx)[plan.frame] ?? 0 }; }
  const within = frame && body && body.sheet.colPx.length === frame.view.sheet.colPx.length && body.sheet.colPx.every((w, i) => Math.abs(w - frame!.view.sheet.colPx[i]!) < 1);
  const find = (re: RegExp) => { const i = form.sheets.findIndex((s, i) => re.test(s.name) && i !== plan.cover && i !== plan.body); return i < 0 || !hasOriginal(plan) ? undefined : i; };
  for (const s of list) {
    const first = s === body;
    if (first && frame && !within) { const lid = h("div", { className: "lid" }, frame.view.el); add({ key: "frame", title: "ページ枠", pick: "frame", el: lid, sheet: frame.view.sheet, edit: frame, height: frame.high, before: plan.body }); }
    add({ key: s.kind === "body" ? `body:${list.filter((x) => x.kind === "body").indexOf(s)}` : s.kind, title: s.sheet.name, pick: s.kind === "body" ? "body" : s.kind, el: paperOf(s.sheet), sheet: s.sheet, zones: s.zones,
      ...(first && within && { edit: frame }), before: s.kind === "history" ? find(/(改訂|変更|改定|更新)履歴/) : s.kind === "toc" ? find(/目次/) : first && within && plan.body >= 0 && hasOriginal(plan) ? plan.body : undefined });
  }
  return out;
}
/** キャンバスを描く。動かしている途中と、キャンバスの上で文字を直している途中は、そのままにする */
function drawCanvas(): void {
  if (dragging() || inline || $("work").hidden) return;
  const held = (document.activeElement as HTMLElement | null)?.closest<HTMLElement>("#world [data-id]")?.dataset.id;
  cards = makeCards();
  const both = comparing && hasOriginal(plan), after = Math.max(0, ...cards.map((c) => c.box.height));
  const rest = both ? form.sheets.map((_, i) => i).filter((i) => !cards.some((c) => c.before === i)) : [];
  const old = (i: number): Card => { const s = onPage(form.sheets[i]!); return { key: `old:${i}`, title: `元の様式: ${s.name}`, pick: `sheet:${i}`, box: { x: 0, y: after + GAP * 1.5, width: sum(s.colPx), height: sum(s.rowPx) }, el: paperOf(form.sheets[i]!), sheet: s, zones: [] }; };
  let x = 0;
  const olds: Card[] = [];
  for (const c of cards) {
    const mate = both && c.before !== undefined ? old(c.before) : undefined;
    c.box.x = x;
    if (mate) { mate.box.x = x; olds.push(mate); }
    x += Math.max(c.box.width, mate?.box.width ?? 0) + GAP;
  }
  for (const i of rest) { const c = old(i); c.box.x = x; olds.push(c); x += c.box.width + GAP; }
  cards.push(...olds);
  world.replaceChildren(...cards.map(drawCard));
  if (held) world.querySelector<HTMLElement>(`[data-id="${CSS.escape(held)}"]`)?.focus({ preventScroll: true });
  world.classList.toggle("is-taken", !plan.base); // インポートした様式では、変数の決まったセルに薄く色を付ける
  drawRulers();
}
function drawCard(c: Card): HTMLElement {
  const { edit } = c, lidded = edit && c.pick === "body"; // 本文の上に、直せるページ枠を重ねる
  const el = h("div", { className: `card${now !== undefined && c.pick === now ? " is-now" : ""}`, "data-key": c.key },
    h("button", { type: "button", className: "card-name", onclick: () => choose(c.pick) }, c.title), h("div", { className: "sheet-box" }, c.el));
  Object.assign(el.style, { left: `${c.box.x}px`, top: `${c.box.y}px`, width: `${c.box.width}px`, height: `${c.box.height}px` });
  const at = (b: HTMLElement, box: Box) => Object.assign(b.style, { left: `${box.x}px`, top: `${box.y}px`, width: `${box.width}px`, height: `${box.height}px` });
  c.zones.forEach((z, i) => {
    const key = `${c.key}/${i}`, b = h("button", { type: "button", tabIndex: -1, "data-id": key, className: `zone${now === z.what ? " is-now" : ""}${anchor === key && now === z.what ? " is-anchor" : ""}`, "aria-label": `${NAMES[z.what]}: ${z.text}`, onclick: () => { anchor = key; choose(z.what); } }, h("b", {}, NAMES[z.what]));
    at(b, z.box); el.append(b);
  });
  if (c.key.startsWith("body:") && plan.body >= 0 && !(edit && lidded)) { // 2つ目からの章の枠。押すと、ページ枠を選ぶ
    const first = cards.find((x) => x.edit?.index === plan.body);
    if (first && first.pick === "body") { const b = h("button", { type: "button", tabIndex: -1, className: `zone${now === "frame" ? " is-now" : ""}`, "aria-label": "ページ枠", onclick: () => choose("frame") }, h("b", {}, "ページ枠")); at(b, { x: 0, y: 0, width: c.box.width, height: first.edit!.high }); el.append(b); }
  }
  if (edit) {
    if (lidded) {
      const lid = h("div", { className: `lid${now === "frame" ? " is-now" : ""}`, title: "ページ枠", onclick: () => choose("frame") }, edit.view.el);
      at(lid, { x: 0, y: 0, width: c.box.width, height: edit.high }); el.append(lid);
    }
    el.append(overlay(edit.view, {
      now, flagged: result?.kit.lost ?? [], height: edit.high, choose: (id) => choose(id), edit: write,
      part: (id) => plan.parts.find((p) => p.id === id) ?? lift(form, plan, id),
      moving: (b) => { moving = { ...b, x: b.x + c.box.x, y: b.y + c.box.y }; drawRulers(); },
      move: (id, b) => { moving = undefined; Object.assign(partOf(id), b); changed(true); },
      settled: () => { moving = undefined; drawCanvas(); },
    }));
  }
  if (pick && c.key.startsWith("old:")) {
    const s = form.sheets[Number(c.key.slice(4))]!, xs = starts(s.colPx), ys = starts(s.rowPx);
    for (const { text, range: r } of blocks(s)) {
      if (!text.trim()) continue;
      const b = h("button", { type: "button", className: "zone is-choice", "aria-label": text, onclick: () => take(s, r) });
      at(b, { x: xs[r.col]!, y: ys[r.row]!, width: xs[r.col + r.cols]! - xs[r.col]!, height: ys[r.row + r.rows]! - ys[r.row]! }); el.append(b);
    }
  }
  return el;
}

/** 選んでいるものの、台の上の場所 */
function boxOf(id: Picked): Box | undefined {
  if (id === undefined) return undefined;
  const on = (c: Card, b: Box) => ({ x: c.box.x + b.x, y: c.box.y + b.y, width: b.width, height: b.height });
  for (const c of cards) { const s = c.edit?.view.spots.find((s) => s.id === id); if (s) return on(c, s.box); }
  if (isZone(id) ) {
    const list = cards.flatMap((c) => c.zones.map((z, i) => ({ c, z, key: `${c.key}/${i}` }))).filter(({ z }) => z.what === id);
    const at = list.find(({ key }) => key === anchor) ?? list[0];
    if (at) return on(at.c, at.z.box);
  }
  if (id === "frame") { const c = cards.find((c) => c.edit?.index === plan.body); return c && on(c, { x: 0, y: 0, width: c.box.width, height: c.edit!.high }); }
  const c = cards.find((c) => c.pick === id);
  return c && { ...c.box };
}
/** 見えていなければ、見える所へ動かす。ページは、上の端が見えるようにする */
function reveal(id: Picked): void {
  const b = boxOf(id);
  if (!b) return;
  const page = cards.some((c) => c.pick === id) && !isZone(id);
  desk.show(page ? { ...b, height: Math.min(b.height, desk.room().height / desk.cam.k * 0.8) } : b, "see");
}
/** 最初のページを、全体が見える大きさにする */
function first(): void {
  const c = cards[0];
  if (c) desk.show(narrow.matches ? { ...c.box, height: Math.min(c.box.height, c.box.width * 1.2) } : c.box, "fit", false);
}
function fitAll(): void {
  if (!cards.length) return;
  const right = Math.max(...cards.map((c) => c.box.x + c.box.width)), bottom = Math.max(...cards.map((c) => c.box.y + c.box.height));
  desk.show({ x: 0, y: 0, width: right, height: bottom }, "fit");
}

let moving: Box | undefined, asked = 0;
function drawRulers(): void {
  cancelAnimationFrame(asked);
  asked = requestAnimationFrame(() => {
    if (narrow.matches || $("work").hidden) return;
    const box = moving ?? boxOf(now), { cam } = desk, r = desk.room();
    const mid = { x: (r.x + r.width / 2 - cam.x) / cam.k, y: (r.y + r.height / 2 - cam.y) / cam.k };
    const far = (c: Card) => Math.max(c.box.x - mid.x, mid.x - c.box.x - c.box.width, 0) + Math.max(c.box.y - mid.y, mid.y - c.box.y - c.box.height, 0);
    const c = (box && cards.find((c) => box.x >= c.box.x - 1 && box.x <= c.box.x + c.box.width && box.y >= c.box.y - 1 && box.y <= c.box.y + c.box.height)) ?? [...cards].sort((a, b) => far(a) - far(b))[0];
    const grid: Grid | undefined = c && { x: c.box.x, y: c.box.y, xs: starts(c.sheet.colPx), ys: starts(c.sheet.rowPx) };
    const exact = moving || (now !== undefined && !cards.some((c) => c.pick === now && !isZone(now)));
    rulers($("ruler-x") as HTMLCanvasElement, $("ruler-y") as HTMLCanvasElement, cam, grid, exact ? box : undefined);
  });
}

// ---- 選ぶ、動かす、足す

/** show を付けると、キャンバスの見えるところへ動かす。一覧から選んだときに使う */
function choose(id: Picked, show = false): void {
  if (show && isZone(id) && id !== now) anchor = cards.flatMap((c) => c.zones.map((z, i) => ({ z, key: `${c.key}/${i}` }))).find(({ z }) => z.what === id)?.key ?? "";
  now = id; exporting = false; menu(false);
  if (pick) endPick();
  if (id?.startsWith("sheet:")) comparing = true;
  if (narrow.matches) { if (id === undefined && sheetOpen === "side") sheetOpen = undefined; else if (id !== undefined || show) sheetOpen = "side"; }
  draw();
  const spot = id && world.querySelector<HTMLElement>(`.spot[data-id="${CSS.escape(id)}"]`);
  if (!show && spot) spot.focus({ preventScroll: true });
  if (show || narrow.matches) requestAnimationFrame(() => reveal(id));
}
/** パーツ。様式にもとからあるものなら、パーツに置き換える */
function partOf(id: string): Part {
  let p = plan.parts.find((x) => x.id === id);
  if (!p) { p = lift(form, plan, id)!; plan.gone.push(id); plan.parts.push(p); }
  now = p.id;
  return p;
}
const isPart = (id: Picked): id is string => id !== undefined && (plan.parts.some((p) => p.id === id) || id.includes("/"));
function remove(id: string): void {
  const i = plan.parts.findIndex((p) => p.id === id), sheet = sheetOf(plan, id);
  if (i >= 0) plan.parts.splice(i, 1); else plan.gone.push(id);
  now = sheet === plan.cover ? "cover" : "frame";
  changed(true);
  canvas.focus({ preventScroll: true });
}
/** 様式から、見出しや表の見た目を写す */
function take(s: FormSheet, r: Range): void {
  const { look } = plan;
  if (pick === "table") { look.table = tableLook(s, rowAt(s, r)); look.found.table = true; }
  else if (pick) {
    const i = Number(pick[1]) - 1;
    look.headings[i] = { ...headingLook(s, r), indent: look.headings[i]!.indent };
    look.found[pick] = true;
  }
  endPick();
  changed(true);
  requestAnimationFrame(() => reveal(now));
}

/** キャンバスの上で、文字を直す。変数だけのときは、サンプル値を直す */
let inline: { done(): void } | undefined;
function write(id: string): void {
  const own = plan.parts.find((p) => p.id === id), item = own ? undefined : itemOf({ form, plan }, id);
  const c = cards.find((c) => c.edit?.view.spots.some((s) => s.id === id)), spot = c?.edit!.view.spots.find((s) => s.id === id), layer = world.querySelector<HTMLElement>(`[data-key="${c?.key}"] .layer`);
  if (!spot || !layer || (own && own.kind !== "text") || item?.picture !== undefined) return;
  if (now !== id) choose(id);
  const text = own?.kind === "text" ? own.text : plan.texts[id] ?? item!.text, [key] = used(text), only = key && text.trim() === `{{${key}}}`;
  const value = only ? plan.samples[key] || exampleOf(key) : text, look = (own ?? lift(form, plan, id)) as Extract<Part, { kind: "text" }>;
  const area = h("textarea", { className: "inline", value, "aria-label": only ? `サンプル値: ${labelOf(key)}` : "テキスト" });
  const note = h("p", { className: "inline-note" }, only ? `サンプル値: ${labelOf(key)}。文書ごとに変わります` : "テキスト。外側をクリックすると確定します");
  const left = own?.kind === "text" && own.label ? own.label.width : 0;
  Object.assign(area.style, { left: `${spot.box.x + left}px`, top: `${spot.box.y}px`, width: `${Math.max(120, spot.box.width - left)}px`, height: `${Math.max(28, spot.box.height)}px`, fontSize: `${(look.font.size ?? 11) * 4 / 3}px`, fontFamily: `"${look.font.name ?? plan.look.font}", "Hiragino Sans", "Noto Sans CJK JP", sans-serif`, fontWeight: look.font.bold ? "700" : "", textAlign: look.h === "general" ? "left" : look.h });
  Object.assign(note.style, { left: `${spot.box.x + left}px`, top: `${spot.box.y}px` });
  const fresh = world.querySelector<HTMLElement>(`[data-key="${c!.key}"] .layer`)!;
  const done = () => {
    if (!inline) return;
    inline = undefined; area.remove(); note.remove();
    if (area.value === value) return drawCanvas();
    if (only) plan.samples[key] = area.value.trim();
    else if (own?.kind === "text") own.text = area.value;
    else setText(api, item!, area.value);
    changed(true);
  };
  inline = { done };
  fresh.append(area, note);
  area.focus({ preventScroll: true }); area.select();
  area.addEventListener("blur", done);
  area.addEventListener("keydown", (e) => { if (e.key === "Escape" || (e.key === "Enter" && (e.metaKey || e.ctrlKey || (only && !e.isComposing)))) { e.preventDefault(); e.stopPropagation(); done(); canvas.focus({ preventScroll: true }); } });
}

const image = $("image") as HTMLInputElement;
let onImage: (data: Picture) => void;
function chooseImage(done: typeof onImage): void { onImage = done; image.click(); }
image.addEventListener("change", () => {
  const file = image.files?.[0];
  image.value = "";
  if (file) readImage(file).then((data) => onImage({ ...data, name: file.name.replace(/\.[^.]+$/, "") }), () => say(`${file.name} は、画像として読み込めません`));
});

const TOOLS: [Adding, string, string, Icon, string][] = [
  ["text", "テキスト", "固定のテキスト", "text", "T"], ["key", "変数", "題名や日付など、文書ごとに変わる値", "key", "K"], ["image", "ロゴ", "画像のファイル", "image", "I"],
  ["stamps", "押印欄", "承認、審査など", "stamps", "S"], ["box", "四角", "枠や色の帯", "box", "R"], ["line", "線", "区切り線", "line", "L"],
];
/** ツールを持つ。指で使うときと画像は、空いた所にすぐ置く */
function hold(kind: Adding | undefined): void {
  inline?.done();
  kitOpen = false;
  if (kind && !cards.some((c) => c.edit)) { say("表紙かページ枠を追加すると、パーツを配置できます"); kind = undefined; }
  tool = undefined;
  if (kind === "image" || (kind && (narrow.matches || matchMedia("(pointer: coarse)").matches))) place(kind);
  else tool = kind;
  drawTools(); drawBanner();
}
type Blank<T> = T extends Part ? Omit<T, "id" | "sheet" | keyof Box> : never;
/** パーツを置く。場所を決めていなければ、空いた所を探す */
function place(kind: Adding, where?: { card: Card; box: Box; drawn: boolean }): void {
  const sheet = isPart(now) ? sheetOf(plan, now) : now === "frame" ? plan.body : plan.cover;
  const card = where?.card ?? cards.find((c) => c.edit?.index === sheet) ?? cards.find((c) => c.edit);
  if (!card) return;
  const { view, index, high } = card.edit!, step = gridStep(view.sheet), snap = snapper(view.sheet);
  const put = (part: Blank<Part>, width: number, height: number) => {
    const fit = (v: number, by: number) => (part.kind === "image" ? v : Math.max(1, Math.round(v / by)) * by);
    const size = { width: Math.min(fit(width, step.x), view.width), height: Math.min(fit(height, step.y), high) };
    const spot = !where ? freeSpot(size, view.spots.filter((s) => !s.hollow).map((s) => s.box), view.sheet, high)
      : where.drawn ? where.box : clamp({ x: snap.x(where.box.x), y: snap.y(where.box.y - size.height / 2), ...size }, view.width, high);
    const p = { ...part, id: partId(), sheet: index, ...spot } as Part;
    plan.parts.push(p);
    record(true); later();
    choose(p.id, !where);
    if (where && kind === "text") write(p.id);
  };
  if (kind === "image") return chooseImage(({ data, ext, width, height, name }) => { const k = Math.min(1, 200 / width, 100 / height); put({ kind, data, ext, alt: name }, width * k, height * k); });
  const { look } = plan, edge = { line: look.table.line, color: look.table.lineColor }, font = { size: look.size, color: look.color }, plainText = { kind: "text" as const, h: "left" as const, v: "center" as const, fill: null, border: {}, font };
  if (kind === "text") return put({ ...plainText, text: "テキストを入力" }, 200, 40);
  if (kind === "box") return put({ ...plainText, text: "", border: framed("box", edge) }, 200, 100);
  if (kind === "line") return put({ ...plainText, text: "", border: framed("bottom", edge) }, 300, 20);
  if (kind === "stamps") { const { id: _, sheet: __, x: ___, y: ____, width, height, ...rest } = stampPart(look, { x: 0, y: 0, width: 240, height: 100 }, ["承認", "審査", "作成"]); return put(rest, width, height); }
  const taken = placeholders(form, plan), key = ["title", "document_id", "version", "date", "author", ...KEYS.map((k) => k.key)].find((k) => !taken.includes(k)) ?? "title";
  put({ ...plainText, text: `{{${key}}}`, border: framed("box", edge), label: { text: labelOf(key), width: Math.min(100, (where?.drawn ? where.box.width : 300) / 2), font: { size: 9, color: look.table.headColor }, fill: look.table.headFill } }, 300, 40);
}
// ツールを持っている間は、押した所かドラッグした範囲に置く
canvas.addEventListener("pointerdown", (e) => {
  if (!tool || e.button || desk.hand || (e.target as Element).closest(".over")) return;
  e.preventDefault(); e.stopPropagation();
  const kind = tool, p = desk.at(e), card = cards.find(({ box: b, edit }) => edit && p.x >= b.x && p.x <= b.x + b.width && p.y >= b.y && p.y <= b.y + edit.high);
  if (!card) { say("パーツは、表紙かページ枠に配置できます"); return; }
  const { view, high } = card.edit!, snap = snapper(view.sheet), step = gridStep(view.sheet), local = (m: PointerEvent) => { const q = desk.at(m); return { x: Math.max(0, Math.min(view.width, q.x - card.box.x)), y: Math.max(0, Math.min(high, q.y - card.box.y)) }; };
  const from = local(e), band = h("div", { className: "band" });
  let box: Box | undefined;
  const move = (m: PointerEvent) => {
    const to = local(m);
    if (!box && Math.hypot(m.clientX - e.clientX, m.clientY - e.clientY) < 5) return;
    const [x1, x2] = [snap.x(Math.min(from.x, to.x)), snap.x(Math.max(from.x, to.x))], [y1, y2] = [snap.y(Math.min(from.y, to.y)), snap.y(Math.max(from.y, to.y))];
    box = clamp({ x: x1, y: y1, width: Math.max(step.x, x2 - x1), height: Math.max(step.y, y2 - y1) }, view.width, high);
    moving = { ...box, x: box.x + card.box.x, y: box.y + card.box.y };
    Object.assign(band.style, { left: `${moving.x}px`, top: `${moving.y}px`, width: `${box.width}px`, height: `${box.height}px` });
    if (!band.isConnected) world.append(band);
    drawRulers();
  };
  const end = (m: PointerEvent) => {
    removeEventListener("pointermove", move); removeEventListener("pointerup", end); removeEventListener("pointercancel", end);
    band.remove(); moving = undefined;
    addEventListener("click", (c) => { c.stopPropagation(); c.preventDefault(); }, { capture: true, once: true }); // 置いた直後の「押した」で、選び直さない
    setTimeout(() => { if (m.type === "pointerup") { hold(undefined); place(kind, { card, box: box ?? { ...from, width: 0, height: 0 }, drawn: Boolean(box) }); } });
  };
  addEventListener("pointermove", move); addEventListener("pointerup", end); addEventListener("pointercancel", end);
}, true);
// 紙の何もない所ではそのページを、紙の外では全体を選ぶ
canvas.addEventListener("click", (e) => {
  const t = e.target as Element;
  if (t.closest("button, textarea, .over, .lid")) return;
  const key = t.closest<HTMLElement>(".card")?.dataset.key;
  choose(narrow.matches ? undefined : cards.find((c) => c.key === key)?.pick);
});

// ---- 右の欄が使う、画面の様子と操作

const api: Desk = {
  get form() { return form; }, get plan() { return plan; }, get result() { return result; }, get now() { return now; }, get comparing() { return comparing; }, get exporting() { return exporting; }, get post() { return post; },
  get manual() { return manual; }, get own() { return own; }, set own(v) { own = v; },
  changed, remove,
  choose: (id) => choose(id, !isPart(id)),
  close() { exporting = false; if (narrow.matches) sheetOpen = undefined; draw(); },
  /** 使うシートや枠の行数が変わったので、変数の見当を付け直す */
  again() {
    const { samples } = plan;
    plan.texts = {}; plan.samples = {};
    guessTexts(form, plan);
    for (const [id, v] of Object.entries(manual)) { if (v === null) delete plan.texts[id]; else plan.texts[id] = v; }
    plan.samples = { ...plan.samples, ...samples };
    changed(true);
  },
  turn(to) { form = turn(form, plan, to); changed(true); requestAnimationFrame(first); },
  pageOn,
  copyLook(what) {
    if (!pick) compared = comparing;
    pick = what; comparing = true;
    if (narrow.matches) sheetOpen = undefined;
    draw();
    const c = cards.find((c) => c.key === `old:${plan.body}`) ?? cards.find((c) => c.key.startsWith("old:") && c.key !== `old:${plan.cover}`) ?? cards.find((c) => c.key.startsWith("old:"));
    if (c) requestAnimationFrame(() => desk.show({ ...c.box, height: Math.min(c.box.height, c.box.width) }, "fit"));
  },
  pickImage: chooseImage,
  ground(sheet) {
    const e = cards.find((c) => c.edit?.index === sheet)?.edit;
    if (e) return { sheet: e.view.sheet, width: e.view.width, height: e.high };
    const s = form.sheets[sheet]!;
    return { sheet: s, width: sum(s.colPx), height: sheet === plan.body ? starts(s.rowPx)[plan.frame]! : sum(s.rowPx) };
  },
};
function pageOn(page: "cover" | "frame" | "history" | "toc", on: boolean): void {
  if (page === "history" || page === "toc") plan.look[page].use = on;
  if (page === "cover") plan.cover = on ? 0 : -1;
  if (page === "frame") {
    plan.body = on ? 1 : -1;
    if (on && !plan.parts.some((p) => p.sheet === 1)) { const f = frameParts(plan.look, 1, form.sheets[1]!.colPx.length); plan.frame = f.frame; plan.parts.push(...f.parts); }
    if (plan.bars) plan.bars.header = on ? { left: "", center: "", right: "" } : { left: "{{title}} {{subtitle}}", center: "", right: "{{document_id}}" };
    if (on && !plan.frame) plan.frame = 3;
  }
  now = page; exporting = false;
  changed(true);
  if (on) { const mine = count; const wait = () => { if (count === mine) setTimeout(wait, 60); else setTimeout(() => { if (now === page) reveal(page); }, 120); }; wait(); }
}

// ---- まわりの欄

function draw(): void {
  const work = $("work");
  work.dataset.sheet = narrow.matches ? sheetOpen ?? "" : "";
  const name = $("name") as HTMLInputElement;
  if (document.activeElement !== name) name.value = plan.name;
  drawCanvas(); drawTree(); drawTools(); drawBanner(); drawTrouble(); drawActions(); drawSide();
}
function drawSide(): void {
  const side = $("side"), open = [...side.querySelectorAll("details[open]")].map((d) => (d as HTMLElement).dataset.name), at = exporting ? "export" : now ?? "", top = side.scrollTop;
  side.replaceChildren(...panel(api));
  for (const d of side.querySelectorAll("details")) if (open.includes(d.dataset.name)) d.open = true;
  side.scrollTop = at === onSide ? top : 0;
  onSide = at;
}
function drawActions(): void {
  $("actions").replaceChildren(...[
    hasOriginal(plan) && h("button", { type: "button", className: "button", "aria-pressed": String(comparing), title: "元の様式を、出力の下に並べて比較します", onclick: () => { pick = undefined; comparing = !comparing; if (narrow.matches) sheetOpen = undefined; draw(); requestAnimationFrame(comparing ? fitAll : first); } }, "比較"),
    h("button", { type: "button", className: "button primary", "aria-pressed": String(exporting), onclick: () => { exporting = !exporting; if (narrow.matches) sheetOpen = exporting ? "side" : undefined; draw(); } }, "エクスポート"),
  ].filter((x) => x !== false));
}
function drawTrouble(): void {
  const box = $("trouble"), lost = (result?.kit.lost ?? []).filter((id) => plan.parts.some((p) => p.id === id));
  const bad = result?.broken ?? [];
  const text = error ? `変換エラー: ${error}` : lost.length ? `Excel に入らないパーツが ${lost.length} 個あります` : bad.length ? `${bad[0]!.split(/[:\n]/)[0]}${bad.length > 1 ? `（ほか ${bad.length - 1} 個）` : ""}` : "";
  box.hidden = !text;
  if (box.dataset.text === text) return; // 同じことを、何度も読み上げない
  box.dataset.text = text;
  box.replaceChildren(h("p", {}, text), !error && lost[0] ? h("button", { type: "button", className: "button", onclick: () => choose(lost[0], true) }, "表示") : "");
}
function drawBanner(): void {
  const box = $("banner"), name = TOOLS.find(([k]) => k === tool)?.[1];
  const text = pick ? (pick === "table" ? "元の様式で、表の見出し行のセルを1つクリックしてください" : `元の様式から、見出し${pick[1]}の参照元にするテキストをクリックしてください`) : tool ? `${name}の配置先をクリックするか、ドラッグしてください` : "";
  box.hidden = !text;
  canvas.classList.toggle("is-placing", Boolean(tool));
  if (box.dataset.text === text) return;
  box.dataset.text = text;
  box.replaceChildren(h("p", {}, text), h("button", { type: "button", className: "button", onclick: () => stop() }, "キャンセル"));
}
/** 置くのと、参照元を選ぶのをやめる */
function stop(): void { const back = Boolean(pick); tool = undefined; endPick(); draw(); if (back) requestAnimationFrame(() => reveal(now)); }
/** 参照元を選び終えたら、比較する並べ方も、選ぶ前に戻す */
function endPick(): void { if (pick) comparing = compared; pick = undefined; }

// 左の一覧

function drawTree(): void {
  const tree = $("tree"), top = tree.scrollTop, open = new Set([...tree.querySelectorAll<HTMLElement>("details[open]")].map((d) => d.dataset.name)), held = (document.activeElement as HTMLElement | null)?.closest<HTMLElement>("#tree [data-go]")?.dataset.go;
  const lost = result?.kit.lost ?? [];
  const row = (id: Picked, name: string, ic: Icon, over: { note?: string; deep?: boolean; off?: boolean; on?: HTMLElement | false } = {}) => h("li", { className: [over.deep && "is-deep", over.off && "is-off", !exporting && now === id && "is-now"].filter(Boolean).join(" ") },
    h("button", { type: "button", className: "go", "data-go": id ?? "all", "aria-current": !exporting && now === id ? "true" : undefined, onclick: () => choose(id, true) }, icon(ic), h("span", {}, name), over.note && h("em", {}, over.note)), over.on);
  const inside = (sheet: number): HTMLElement[] => {
    const list = (id: string, box: Box, el: HTMLElement) => ({ id, box, el });
    const spots = new Map(cards.find((c) => c.edit?.index === sheet)?.edit?.view.spots.map((s) => [s.id, s.box]) ?? []);
    const own = plan.parts.filter((p) => p.sheet === sheet).map((p) => list(p.id, p, row(p.id, partName(p), p.kind === "image" ? "image" : p.kind === "stamps" ? "stamps" : !p.text.trim() ? "box" : used(p.text).length ? "key" : "text", { deep: true, note: lost.includes(p.id) ? "範囲外" : undefined })));
    const all = plan.base ? [] : items(form, plan, sheet), set = (i: Item) => plan.texts[i.id] !== undefined || used(i.text).length > 0;
    const it = (i: Item) => { const keys = used(plan.texts[i.id] ?? i.text).map(labelOf).join("・"); return list(i.id, spots.get(i.id) ?? { x: 0, y: 0, width: 0, height: 0 }, row(i.id, keys || (i.picture !== undefined ? "画像" : (plan.texts[i.id] ?? i.text).replace(/\s+/g, " ") || "空のセル"), i.picture !== undefined ? "image" : keys ? "key" : "text", { deep: true })); };
    const order = (l: ReturnType<typeof list>[]) => l.sort((a, b) => a.box.y - b.box.y || a.box.x - b.box.x).map((x) => x.el);
    const rest = all.filter((i) => !set(i) && (i.text || i.picture !== undefined));
    return [...order([...own, ...all.filter(set).map(it)]), ...(rest.length ? [h("li", { className: "is-deep" }, h("details", { "data-name": `rest${sheet}`, open: rest.some((i) => i.id === now) || undefined }, h("summary", {}, `固定のテキスト ${rest.length}`), h("ul", {}, order(rest.map(it)))))] : [])];
  };
  const { history, toc } = plan.look, base = Boolean(plan.base);
  const on = (page: "cover" | "frame" | "history" | "toc", name: string, is: boolean) => toggle(name, is, (v) => pageOn(page, v));
  const group = (title: string, ...kids: (HTMLElement | HTMLElement[] | false)[]) => h("section", {}, h("h2", {}, title), h("ul", {}, ...kids));
  tree.replaceChildren(
    h("ul", {}, row(undefined, "テーマ全体", "whole", { note: "色、フォント" })),
    group("ページ",
      row("cover", "表紙", "page", { off: plan.cover < 0, on: base && on("cover", "表紙", plan.cover >= 0) }), plan.cover >= 0 && inside(plan.cover),
      row("history", base ? "変更履歴" : history.label, "list", { off: !history.use, on: on("history", "変更履歴", history.use) }),
      row("toc", "目次", "list", { off: !toc.use, on: on("toc", "目次", toc.use) }),
      row("frame", "ページ枠", "head", { off: plan.body < 0, on: base && on("frame", "ページ枠", plan.body >= 0) }), plan.body >= 0 && inside(plan.body)),
    group("本文のスタイル", ...([0, 1, 2] as const).map((i) => row(`h${i + 1}`, `見出し${i + 1}`, "text")), row("body", "本文", "text"), row("table", "表", "grid")),
    ...(!hasOriginal(plan) ? [] : [group("元の様式", ...form.sheets.map((s, i) => row(`sheet:${i}`, s.name, "page", { note: i === plan.cover ? "表紙" : i === plan.body ? "ページ枠" : undefined })))]),
  );
  for (const d of tree.querySelectorAll("details")) if (open.has(d.dataset.name)) d.open = true;
  tree.scrollTop = top;
  if (held) tree.querySelector<HTMLElement>(`[data-go="${CSS.escape(held)}"]`)?.focus({ preventScroll: true });
  const at = tree.querySelector<HTMLElement>(".is-now");
  if (at && treeAt !== now) { const [a, b] = [at.getBoundingClientRect(), tree.getBoundingClientRect()]; if (a.top < b.top || a.bottom > b.bottom) tree.scrollTop += a.top - b.top - b.height / 3; }
  treeAt = now;
}
let treeAt: Picked;

// 下のツール

let kitOpen = false;
function drawTools(): void {
  const box = $("tools"), held = (document.activeElement as HTMLElement | null)?.closest<HTMLElement>("#tools [data-tool]")?.dataset.tool;
  const b = (id: string, name: string, ic: Icon, go: () => void, over: Record<string, unknown> = {}, tip = name) => h("button", { type: "button", "data-tool": id, title: tip, "aria-label": tip, onclick: go, ...over }, icon(ic), h("span", { "aria-hidden": "true" }, name));
  const sheet = (which: "list" | "side") => () => { kitOpen = false; sheetOpen = sheetOpen === which ? undefined : which; if (which === "side") exporting = false; draw(); };
  box.replaceChildren(
    h("div", { className: "phone" }, b("list", "レイヤー", "list", sheet("list"), { "aria-pressed": String(sheetOpen === "list") })),
    h("div", { className: "phone" }, b("add", "追加", "add", () => { kitOpen = !kitOpen; drawTools(); }, { "aria-expanded": String(kitOpen) }, "パーツを追加")),
    h("div", { className: kitOpen ? "kit is-open" : "kit" }, b("select", "選択", "select", () => hold(undefined), { "aria-pressed": String(!tool), className: "wide" }, "選択（V）"),
      TOOLS.map(([kind, name, note, ic, key]) => b(kind, name, ic, () => hold(tool === kind ? undefined : kind), { "aria-pressed": String(tool === kind) }, `${name}を追加: ${note}（${key}）`))),
    h("div", {}, b("undo", "戻す", "undo", () => back(undo, redo), { disabled: !undo.length }, "元に戻す"), b("redo", "やり直す", "redo", () => back(redo, undo), { disabled: !redo.length })),
    h("div", { className: "zooms" }, h("button", { type: "button", className: "wide", "aria-label": "縮小", title: "縮小", onclick: () => desk.zoom(desk.cam.k / 1.25) }, "−"), h("button", { type: "button", id: "percent", className: "wide", title: "100% で表示", onclick: () => desk.zoom(1) }), h("button", { type: "button", className: "wide", "aria-label": "拡大", title: "拡大", onclick: () => desk.zoom(desk.cam.k * 1.25) }, "+"), b("fit", "全体", "fit", () => { if (sheetOpen) { sheetOpen = undefined; draw(); } requestAnimationFrame(fitAll); }, {}, "全ページを表示（Shift + 1）")),
    h("div", { className: "phone" }, b("side", "プロパティ", "tune", sheet("side"), { "aria-pressed": String(sheetOpen === "side" && !exporting) })),
  );
  if (held) box.querySelector<HTMLElement>(`[data-tool="${held}"]`)?.focus();
  drawZoom();
}
function drawZoom(): void { const p = document.getElementById("percent"); if (p) { const t = `${Math.round(desk.cam.k * 100)}%`; if (p.textContent !== t) { p.textContent = t; p.setAttribute("aria-label", `いまは ${t}。100% で表示`); } } }

// 左上のメニュー

function menu(open: boolean): void {
  const box = $("menu"), button = $("menu-open");
  if (open) {
    const item = (name: string, go: () => void, note?: string) => h("button", { type: "button", onclick: () => { menu(false); go(); } }, name, note && h("small", {}, note));
    box.replaceChildren(
      h("p", {}, source),
      item("ホームに戻る", () => go(false), "ドラフトは残ります"), h("hr"),
      item("ドラフトをファイルに保存", () => void saveDraft()), item("ファイルを開く", () => anyPicker.click()), h("hr"),
      ...[...document.querySelectorAll<HTMLAnchorElement>(".top-nav a")].map((a) => h("a", { href: a.href, target: "_blank", rel: "noopener" }, a.textContent)), h("hr"),
      item($("mode").title || "画面の明るさ", () => $("mode").click()),
    );
  }
  if (box.hidden === !open) return;
  box.hidden = !open; button.setAttribute("aria-expanded", String(open));
  if (open) box.querySelector<HTMLElement>("button")?.focus(); else if (box.contains(document.activeElement)) button.focus();
}
$("menu-open").append(...[...document.querySelectorAll(".logo > span")].map((s) => s.cloneNode(true)), icon("menu"));
$("menu-open").addEventListener("click", () => menu(Boolean($("menu").hidden)));
addEventListener("pointerdown", (e) => { if (!(e.target as Element).closest("#menu, #menu-open")) menu(false); if (kitOpen && !(e.target as Element).closest("#tools")) { kitOpen = false; drawTools(); } }, true);
const named = $("name") as HTMLInputElement;
named.addEventListener("input", () => { const v = named.value.trim(); if (v) { plan.name = v; record(false); later(); } });
named.addEventListener("change", () => { named.value = plan.name; if (exporting) drawSide(); });
named.addEventListener("keydown", (e) => { if (e.key === "Enter" && !e.isComposing) named.blur(); });

// ---- キー

const typing = (e: Event) => Boolean((e.target as Element).closest?.("input:not([type=checkbox]), textarea, select"));
addEventListener("keydown", (e) => {
  if ($("work").hidden || e.isComposing || document.querySelector("dialog[open]")) return; // モーダルの中のキーは、ブラウザーに任せる
  const mod = e.metaKey || e.ctrlKey, key = e.key.length === 1 ? e.key.toLowerCase() : e.key, t = e.target as Element;
  if (key === "Escape") {
    if (!$("menu").hidden) return menu(false);
    if (kitOpen) { kitOpen = false; return drawTools(); }
    if (tool || pick) return stop();
    if (typing(e)) return (t as HTMLElement).blur();
    if (exporting) return api.close();
    return isPart(now) ? choose(sheetOf(plan, now) === plan.cover ? "cover" : "frame") : choose(undefined);
  }
  if (typing(e)) return;
  if (mod && key === "z") { e.preventDefault(); return e.shiftKey ? back(redo, undo) : back(undo, redo); }
  if (mod && key === "y") { e.preventDefault(); return back(redo, undo); }
  if (mod && key === "d" && isPart(now)) { e.preventDefault(); const p = plan.parts.find((p) => p.id === now) ?? lift(form, plan, now); if (p) duplicate(api, p); return; }
  if (mod && (key === "0" || key === "=" || key === "+" || key === ";" || key === "-")) { e.preventDefault(); return void desk.zoom(key === "0" ? 1 : key === "-" ? desk.cam.k / 1.25 : desk.cam.k * 1.25); }
  if (mod) return;
  const free = t === document.body || t.closest("#canvas, #tree, #tools");
  if (!free) return;
  if (key === " ") { if (t.closest("#canvas") || t === document.body) { e.preventDefault(); desk.hand = true; canvas.classList.add("is-hand"); } return; }
  if (e.shiftKey && e.code === "Digit1") return fitAll();
  if (!e.altKey && !e.shiftKey) {
    if (key === "v") return hold(undefined);
    const found = TOOLS.find(([, , , , k]) => k.toLowerCase() === key);
    if (found) { e.preventDefault(); return hold(found[0]); }
  }
  if (key === "Enter" && tool) { e.preventDefault(); const kind = tool; hold(undefined); return place(kind); }
  if (!isPart(now)) return;
  if (key === "Enter" && !t.closest("#tree, #tools")) { e.preventDefault(); return write(now); }
  if (key === "Delete" || key === "Backspace") { e.preventDefault(); return remove(now); }
  const way = ({ ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] } as const)[key as "ArrowLeft"];
  const at = way && cards.find((c) => c.edit?.view.spots.some((s) => s.id === now))?.edit, spot = at?.view.spots.find((s) => s.id === now);
  if (!way || !at || !spot) return;
  e.preventDefault();
  Object.assign(partOf(now), nudged(at.view, spot, way, e.altKey, e.shiftKey ? 5 : 1, at.high));
  record(false); later(); draw(); reveal(now);
});
const letGo = () => { desk.hand = false; canvas.classList.remove("is-hand"); };
addEventListener("keyup", (e) => { if (e.key !== " ") return; if (desk.hand) e.preventDefault(); letGo(); });
addEventListener("blur", letGo);

// ---- 始める

const picker = $("picker") as HTMLInputElement;
$("open").addEventListener("click", () => picker.click());
picker.addEventListener("change", () => { void pickFile(picker.files?.[0]); picker.value = ""; });
$("example").addEventListener("click", () => void open("画面設計書", SAMPLE));
const anyPicker = $("any-picker") as HTMLInputElement; // 入口と編集中のメニューで同じもの。ドラフトも、エクスポートしたテーマも、様式も選べる
$("file-open").addEventListener("click", () => anyPicker.click());
anyPicker.addEventListener("change", () => { void pickFile(anyPicker.files?.[0], "file-refused"); anyPicker.value = ""; });
document.addEventListener("visibilitychange", () => { if (document.hidden) void flush(); else if (!$("home").hidden) void drawKept(); });
addEventListener("pagehide", () => void flush());
// 書き終わっていない間と、保存できていないときだけ、閉じる前に確かめる
addEventListener("beforeunload", (e) => { const left = dirty || jobs > 0; void flush(); if (left) e.preventDefault(); });
addEventListener("dragover", (e) => { e.preventDefault(); document.body.classList.add("is-over"); });
addEventListener("dragleave", (e) => { if (!e.relatedTarget) document.body.classList.remove("is-over"); });
addEventListener("drop", (e) => { e.preventDefault(); document.body.classList.remove("is-over"); void pickFile(e.dataTransfer?.files[0]); });
narrow.addEventListener("change", () => { if (!$("work").hidden) { sheetOpen = undefined; draw(); requestAnimationFrame(first); } });
let wide = 0;
new ResizeObserver(() => { // スマホの向きを変えたら、最初のページを見せ直す
  const w = canvas.clientWidth, turned = narrow.matches && wide && w && w !== wide && !sheetOpen;
  wide = w || wide;
  if (turned) first(); else drawRulers();
}).observe(canvas);
new MutationObserver(() => drawRulers()).observe(document.documentElement, { attributes: true, attributeFilter: ["data-mode"] }); // 明るさを変えたら、目盛りも描き直す
// スマホで文字を打つ間は、キーボードに隠れない高さに縮める
visualViewport?.addEventListener("resize", () => $("work").style.setProperty("--high", `${visualViewport!.height}px`));
const given = takeHandoff();
if (given) void receive(given); else drawHome();
