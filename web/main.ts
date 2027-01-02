// 画面。原稿か決めごと(Plan)を直すたびに、テーマ一式を作り直し、原稿を Masugrid で変換して見せる。
// 原稿、キャンバス、設定を1つの画面に置き、仕様書もテーマも同じ所で作る。
import "../masugrid/web/zod.ts"; // いちばん先に読み込む
import { strToU8 } from "fflate";
import { convert, SpecError, type DiagramSource, type TemplateSheet, type Theme } from "../masugrid/src/index.ts";
import { readSheets } from "../masugrid/web/preview.ts";
import { bandPick, carryBands, frameFor, isBandSheet, modeOf, onCover, pickOfSheet, readBar, setFrame, setMode, type Bar } from "../src/bands.ts";
import { build, placeholders, TEMPLATE } from "../src/build.ts";
import { blocks, guess, guessTexts, hasOriginal, items, rowsIn, type Item, type Plan } from "../src/guess.ts";
import { sound, toFile, type Draft } from "../src/draft.ts";
import { unpack, type Handoff } from "../src/handoff.ts";
import { exampleOf, KEYS, labelOf, used } from "../src/keys.ts";
import { framed, freeSpot, leafOf, lift, partId, skipIds, snapper, clamp, type Box, type Laid, type Part, type TextPart } from "../src/parts.ts";
import { gridStep, readForm, starts, sum, type Form, type FormSheet, type Range } from "../src/read.ts";
import { byStudio, front, gather, inLink, kinds, decode, looseIn, nameOf, pictures, renamePicture, setFront, setTitle, starter, titleOf, valuesOf } from "../src/manuscript.ts";
import { documentIn, isTheme, openZip, startFrom } from "../src/reopen.ts";
import { frameParts, scratch, stampPart, STARTS, turn, type Orientation, type Start } from "../src/scratch.ts";
import { headingLook, rowAt, tableLook } from "../src/style.ts";
import { letters, board, rulers, type Grid } from "./canvas.ts";
import { compose, lineName, partName, type Composed } from "./compose.ts";
import { h, icon, seg, toggle, type Icon } from "./dom.ts";
import { onPage, paper } from "./draw.ts";
import { dragging, nudged, overlay } from "./editor.ts";
import { gallery } from "./extra.ts";
import { figures, imageBox, type Taken } from "./figures.ts";
import { assetRows } from "./assets.ts";
import { rawSheets, rolesOf } from "./template.ts";
import { dropped, sort } from "./incoming.ts";
import { takeHandoff } from "./handoff.ts";
import * as keep from "./keep.ts";
import { designOf, DESIGNS, designsOf, dropSection, isReserved, labelFor, looksOf, places, presetOf, setDesign, setRevisions, tidyLooks, type Place } from "../src/sections.ts";
import { writer, type Note } from "./manuscript.ts";
import { cloned, mates, restack, shifted, spread, union } from "../src/arrange.ts";
import { fileBase, itemOf, panel, setText, sheetOf, STANDARD, type Aside, type Desk, type Pick as Picked, type Picture, type Result, type Sample } from "./panels.ts";
import { readImage } from "./parts.ts";
import { brush, dab } from "./rich.ts";
import { lineOf, placeOf, regions, type Region, type Zone } from "./regions.ts";
import { save } from "./save.ts";
import { yamlPane } from "./yaml.ts";
import { applyYaml, lineOf as yamlLine, type Problem } from "../src/yaml.ts";
import example from "../examples/form.xlsx";
import corporate from "../themes/corporate-blue.yaml";
import formal from "../themes/formal.yaml";
import minimal from "../themes/minimal.yaml";
import modern from "../themes/modern.yaml";

const $ = (id: string) => document.getElementById(id)!;
type Adding = "text" | "key" | "image" | "stamps" | "box" | "line" | "paint";
/** 変換した Excel の、キャンバスに出す分。作り直しに失敗したときは、前のものを見せ続ける */
interface Shown { sheets: { sheet: TemplateSheet; kind: "history" | "toc" | "body"; zones: Region[]; from?: { name: string; at: number } }[]; cover?: TemplateSheet }

let form: Form, plan: Plan;
let now: Picked; // 選んでいるもの
let also: string[] = []; // now と一緒に選んでいるパーツ
let nth = 0; // 同じ名前のセクションのうち、選んでいるもの
let anchor = ""; // 同じ見た目のものが並ぶとき、そのうちの押したところ
let tool: Adding | undefined; // これから置くパーツ
let pick: Sample | undefined; // 様式から見た目を選んでいる途中
let comparing = false, compared = false; // compared は、参照元を選ぶ前に比較していたか
let asset: string | undefined; // アセットの欄で見ている画像
let aside: Aside | undefined; // 右の欄に、選んでいるものの代わりに出しているもの
let sheetOpen: "list" | "side" | undefined; // 狭い画面で、下に出している欄
let manual: Record<string, string | null> = {}; // 画面で直した変数。見当を付け直しても残す。null は元の文字のまま
let own: string | undefined; // 書いた原稿。なければ、テーマから作った見本
let doc = false; // 仕様書として作っているか。テーマだけを作るときは false
let before: { own?: string } | undefined; // .md で置き換える前の原稿
let images: Record<string, Uint8Array> = {}; // 原稿の画像。名前は nameOf でそろえる
let result: Result | undefined, shown: Shown | undefined;
let error = "", source = "", arrive = false;
let post: { name?: string; whole?: boolean } = {}; // 投稿のモーダルで書いた表示名と、表紙と枠も含めるか
const narrow = matchMedia("(max-width: 860px), (max-height: 480px)");
/** いまの原稿 */
const text = (): string => own ?? result?.kit.sample ?? "";
const UNTITLED = "無題の仕様書";
/** 左上と一覧に出す名前 */
const nameNow = (): string => (doc ? titleOf(text()) || UNTITLED : plan.name);
/** エクスポートするファイルの名前 */
const baseNow = (): string => (doc ? fileBase(nameNow(), "spec") : fileBase(plan.name));
/** 表紙と枠に見せる値を入れた決めごと。原稿を書いていれば、その文書情報を使う */
const seen = (): Plan => (own === undefined ? plan : { ...plan, samples: valuesOf(own, placeholders(form, plan)) });
/** ブラウザーに覚えておく、画面の好み */
const wish = (key: string, value?: string): string | null => {
  try { if (value === undefined) return localStorage.getItem(`masugrid-studio-${key}`); localStorage.setItem(`masugrid-studio-${key}`, value); } catch { /* 使えなければ、覚えない */ }
  return null;
};

/** ドラフトのファイルに残す、前の版と同じ形の場所 */
const PLACE = () => ({ step: "cover", sheet: Math.max(0, plan.cover >= 0 ? plan.cover : plan.body) });

// ---- 入口

const YAML: Record<string, string> = { "corporate-blue": corporate, formal, minimal, modern };
const starts_ = STARTS.map((s): Start => ({ ...s, yaml: YAML[s.id] }));
let side: Orientation = "portrait";
let making: "doc" | "theme" = wish("making") === "doc" ? "doc" : "theme"; // 初めは「テーマだけ」。前に選んだものがあれば、それにする

function drawHome(): void {
  void drawKept();
  drawStarts();
}
/** テーマの一覧。表紙を小さく描いたボタンを並べる */
async function looks(side: Orientation, note: boolean, go: (s: Start, made: { form: Form; plan: Plan }) => void): Promise<HTMLElement[]> {
  const all = [...starts_, ...await gallery()];
  return (await Promise.all(all.map(async (s) => {
    try {
      const made = await startFrom(s, starts_, side), view = compose(made.form, made.plan, Math.max(0, made.plan.cover));
      view.el.classList.remove("sheet-grid");
      const thumb = h("span", { className: "thumb", "aria-hidden": "true" }, view.el);
      thumb.style.aspectRatio = `${view.width} / ${view.height}`;
      new ResizeObserver(() => { view.el.style.transform = `scale(${thumb.clientWidth / view.width})`; }).observe(thumb);
      return h("li", {}, h("button", { type: "button", onclick: () => go(s, { form: made.form, plan: copy(made.plan) }) }, thumb, h("strong", {}, s.name), note && h("small", {}, s.note)));
    } catch (e) { console.warn(e); return undefined; } // 新しい版の設定を使うテーマは、出さない
  }))).filter((x) => x !== undefined);
}
let listing = 0;
function drawStarts(): void {
  const mine = ++listing;
  $("side-of").replaceChildren(
    h("div", {}, h("span", {}, "作るもの"), seg("作るもの", [["仕様書", "doc"], ["テーマだけ", "theme"]] as const, making, (v) => { making = v; wish("making", v); drawStarts(); })),
    h("div", {}, h("span", {}, "用紙"), seg("用紙の向き", [["縦", "portrait"], ["横", "landscape"]] as const, side, (v) => { side = v; drawStarts(); })));
  $("making-note").textContent = making === "doc" ? "テーマを1つ選ぶと、すぐに原稿を書き始められます。見た目は、書きながら編集も変更もできます。" : "近いデザインを1つ選びます。テキスト、色、レイアウトは、選んだあとにすべて編集できます。";
  $("md-entry").hidden = making !== "doc";
  void looks(side, true, (s, made) => void begin(s, made)).then((list) => { if (mine === listing) $("starts").replaceChildren(...list); });
}
function go(work: boolean): void {
  $("home").hidden = work; $("work").hidden = !work;
  document.body.classList.toggle("is-work", work);
  if (!work) { drawHome(); scrollTo(0, 0); return; }
  draw();
  if (arrive) first(); // 初めて開いたときは、最初のページを見せる
}
async function begin(s: Start, made: { form: Form; plan: Plan }): Promise<void> {
  await flush();
  ({ form, plan } = made);
  source = s.id === "blank" ? "白紙から新規作成しました" : `${s.name} をもとに新規作成しました`;
  start(fresh());
}
const today = () => { const d = new Date(); return `${d.getFullYear()}/${String(d.getMonth() + 1).padStart(2, "0")}/${String(d.getDate()).padStart(2, "0")}`; };
/** 変更履歴に書く列。出力しないテーマでは undefined */
const columns = () => (plan.look.history.use ? (plan.look.history.columns ?? STANDARD).filter((c) => c.field !== "no").map(({ label, field }) => ({ label, field })) : undefined);
/** 新しい仕様書の、書き始めの原稿。会社名や作成者など、文書ごとに変わらないものは引き継ぐ */
function blankText(from?: string): string {
  const { title: _, subtitle: __, document_id: ___, version: ____, date: _____, ...rest } = (from && front(from)?.fields) || {};
  return starter(placeholders(form, plan), columns() ?? [], today(), rest);
}
/** いまの見た目のまま、別の仕様書を書き始める。いまのドラフトは残る */
async function another(): Promise<void> {
  await flush();
  const from = doc ? text() : undefined, name = doc ? nameNow() : plan.name;
  plan = copy(plan);
  const ready = doc ? undefined : own, pics = ready ? images : {}, next = ready ?? blankText(from); // テーマの確認に使っていた原稿があれば、それで始める
  source = `「${name}」のテーマで新規作成しました`;
  start({ manual: { ...manual }, own: next, doc: true, images: pics });
  dirty = true; void flush(); // もとのドラフトとは別のものなので、すぐに残す
  say("同じテーマで、新しい仕様書を作りました。もとのドラフトは、ホームから開けます");
}
/** 新しい様式か、新しい出発点で始める。at は、ドラフトの続きのときと、仕様書を始めるときに渡す */
function start(at?: Pick<Draft, "manual" | "own" | "doc" | "before" | "images">, entry?: keep.Entry): void {
  clearTimeout(timer); count++; // 前のものを作り直している途中なら、捨てる
  charts.forget();
  manual = at?.manual ?? {}; own = at?.own; doc = at?.doc === true; before = at?.before; post = {}; now = pick = tool = result = shown = undefined; error = ""; cautions = [];
  images = at?.images ?? {}; // 原稿で使っていない画像も残す。アセットの欄で、見て消せる
  comparing = false; aside = undefined; arrive = true; sheetOpen = undefined; onSide = "";
  const last_ = wish("view");
  view = !doc ? "canvas" : last_ === "write" || last_ === "canvas" ? last_ : "split";
  small = doc ? "write" : "canvas";
  pen.openInfo(false); pen.notes([]); pen.set(own ?? "", true); yaml.reset();
  undo.length = redo.length = 0; last = snap();
  kept = { id: entry?.id ?? keep.newId(), entry, form: entry && form, images: entry && images, state: entry ? "saved" : "fresh" };
  drawState();
  go(true);
  later(false);
  clearTimeout(timer); void make();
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

/** 開けなかった理由などを、入口では押したボタンの近くに、編集画面では下に出す。act は、知らせに付けるボタン */
let quiet = 0;
const say = (text: string, at = "refused", time = 8000, act?: [string, () => void]) => {
  for (const id of ["file", "refused", "file-refused"]) $(id).replaceChildren(...(id === ($("work").hidden ? at : "file") && text ? [id === "file" ? h("p", {}, text) : text] : []));
  if (act && !$("work").hidden) $("file").append(h("button", { type: "button", className: "button", onclick: () => { say(""); act[1](); } }, act[0]));
  clearTimeout(quiet);
  quiet = setTimeout(() => { $("file").replaceChildren(); }, act ? Math.max(time, 15_000) : time) as unknown as number;
};
/** プレイグラウンドから引き継いだ原稿とテーマで、新しいドラフトを始める。ほかのドラフトには触れない */
async function receive(given: Handoff | "missing"): Promise<void> {
  const fail = async (why: string) => { drawStarts(); await drawKept(); $("gone").textContent = `プレイグラウンドの原稿を引き継げませんでした。${why}`; };
  if (given === "missing") return fail("プレイグラウンドのリンクを、同じタブで開いてください");
  let notes: string[];
  try { ({ form, plan, notes } = await unpack(given, starts_)); } catch (e) { console.error(e); return fail("プレイグラウンドに戻って、ほかのテーマを選んでください"); }
  source = `プレイグラウンドの原稿と「${given.name}」から始めました`;
  const own = given.text.trim() ? given.text : undefined;
  if (own) plan.samples = {}; // 見せる値は原稿から取る。テーマのファイルに、この文書の値を残さない
  start({ manual: {}, own, doc: own !== undefined });
  if (own && pictures(own).length) notes.push("画像は、画像のファイルをドロップすると入ります");
  say([own ? "プレイグラウンドの原稿を引き継ぎました" : "", ...notes].filter(Boolean).join("。"), "file", notes.length ? 20_000 : 8000);
}
interface Made { form: Form; plan: Plan; name: string; source: string; own?: string }
/** Excel の様式を読む。読めなければ、理由を出して undefined を返す */
function readBook(name: string, data: Uint8Array, at?: string): Made | undefined {
  try {
    const form = readForm(data);
    if (!form.sheets.some((s) => s.cells.size || s.shapes.length)) throw new SpecError("テキストの入ったシートがありません");
    return { form, plan: guess(form, name), name, source: data === SAMPLE ? "サンプル様式（架空の会社）をインポートしました" : `${name}.xlsx をインポートしました` };
  } catch (e) {
    if (!(e instanceof SpecError)) console.error(e);
    say(`${name} を開けません。${e instanceof SpecError ? e.message : "パスワードの付いた Excel や、古い .xls ではないか確かめてください"}`, at);
    return undefined;
  }
}
async function open(name: string, data: Uint8Array): Promise<void> {
  const next = readBook(name, data);
  if (!next) return;
  say("");
  await flush();
  ({ form, plan, source } = next);
  start(fresh());
}
/** 選んだ「作るもの」に合わせた、始め方 */
const fresh = (): Parameters<typeof start>[0] => (making === "doc" ? { manual: {}, own: blankText(), doc: true } : undefined);
const SAMPLE = example as unknown as Uint8Array;
const bytes = async (f: File) => new Uint8Array(await f.arrayBuffer());

/** 選んだか、ドロップしたファイルを開く。何に使うかは、ファイルの種類と、いま作っているもので決まる */
async function openFiles(files: File[], at?: string): Promise<void> {
  if (!files.length) return;
  const { texts, images: pics, zips, books, others } = sort(files), here = !$("work").hidden, first = zips[0] ?? books[0], md = texts[0];
  if (!first && !md && !pics.length) return say(`${others[0]?.name ?? "フォルダー"} は開けません。.md、.xlsx、画像、Studio で保存した .zip を選んでください`, at);
  const words = md && decode(await bytes(md)), stem = (f: File) => f.name.replace(/\.[^.]+$/, "");
  const more = [texts.length > 1 && `ほかの .md ${texts.length - 1} 個`, zips.length + books.length > 1 && "2つ目からのテーマや様式"].filter(Boolean), rest = more.length ? `。${more.join("と、")}は開いていません` : "";
  let look: Made | undefined;
  if (first === undefined) { /* 見た目は変えない */ }
  else if (first === books[0]) { if (!(look = readBook(stem(first), await bytes(first), at))) return; }
  else {
    let draft: Draft;
    try {
      const data = await bytes(first), inside = documentIn(data), theme = isTheme(data);
      if (inside) return openFiles([...inside.map((f) => new File([f.data as BlobPart], f.name)), ...files.filter((f) => f !== first)], at);
      draft = await openZip(data, starts_);
      if (theme) look = { ...draft, name: draft.plan.name };
      else { const why = await resume(draft); return say(why ? `${first.name} を開けません。${why}` : `${first.name} を開きました${md || pics.length ? "。ほかのファイルは使っていません" : ""}`, at); }
    } catch (e) {
      if (!(e instanceof SpecError)) console.error(e);
      return say(`${first.name} を開けません。${e instanceof SpecError ? e.message : "ファイルが壊れています"}`, at);
    }
    if (here && doc) skipIds(look.plan.parts);
  }
  const lost = look?.plan.more ? "。元の様式はエクスポートに含まれないため、比較はできません" : "";

  if (here && doc) {
    if (look) { wear(look); say(`この仕様書のテーマを「${look.name}」に変更しました${words === undefined ? rest : ""}`, at, 8000, ["元に戻す", () => back(undo, redo)]); }
    if (words !== undefined) replace(md!.name, words, rest);
    if (pics.length) await addImages(pics, words === undefined ? "list" : "with");
    return;
  }
  if (here && !look) { // テーマを作っている途中。原稿を入れても、テーマのまま
    if (words !== undefined) replace(md!.name, words, rest);
    if (pics.length) await addImages(pics, words === undefined ? "list" : "with");
    return;
  }
  // ここからは、新しく始める
  if (!look && words === undefined) return say("画像は、仕様書を開いてからドロップしてください", at);
  if (look && words === undefined) {
    if (!here && first === books[0]) { await flush(); ({ form, plan, source } = look); skipIds(plan.parts); start(fresh()); return say(`${first!.name} を開きました${rest}`); }
    const why = await resume({ ...PLACE_, manual: {}, ...look });
    return say(why ? `${first!.name} を開けません。${why}` : `${first!.name} を開きました${lost}${rest}`, at);
  }
  await flush();
  if (look) { ({ form, plan } = look); skipIds(plan.parts); } else ({ form, plan } = await scratch(starts_[0]!, side));
  source = `${md!.name} を開きました`;
  start({ manual: {}, own: words!, doc: true });
  dirty = true; void flush(); // 手元のファイルの写しなので、直す前でも残しておく
  say(`${md!.name}${pics.length ? ` と、画像 ${pics.length} 個を開きました` : " を開きました"}${look ? "" : `。テーマは ${starts_[0]!.name} です`}${rest}`, "file", 8000);
  if (pics.length) await addImages(pics, "with");
}
const PLACE_ = { step: "cover", sheet: 0 };

/** 原稿を、開いた .md に置き換える。前の原稿は、メニューからも戻せる */
function replace(name: string, next: string, rest = ""): void {
  if (next === own) return say(`${name} は、いまの原稿と同じ内容です`);
  before = own === undefined ? {} : { own };
  own = next;
  pen.set(own, true);
  if (!hasPen()) setView("split"); else if (narrow.matches) sheetOpen = undefined;
  changed(true);
  say(`原稿を ${name} に置き換えました${rest}`, "file", 8000, ["元に戻す", () => back(undo, redo)]);
}
/** 置き換える前の原稿に戻す。いまの原稿と入れ替えるので、もう一度押すと元どおりになる */
function swapBack(): void {
  const now = own === undefined ? {} : { own };
  own = before?.own; before = now;
  pen.set(own ?? "", true);
  changed(true);
  say("前の原稿に戻しました", "file", 8000, ["元に戻す", () => back(undo, redo)]);
}
/** 見た目だけを、ほかのテーマか様式に替える。原稿はそのまま */
function wear(next: { form: Form; plan: Plan }): void {
  const worn = looksOf(plan), { bands } = plan, { sections: kept = looksOf(next.plan) } = next.plan;
  ({ form, plan } = next);
  plan.sections = { ...worn, ...kept }; // 原稿で使っているセクションの見た目は、テーマを替えても残す
  form = carryBands(form, plan, bands);
  manual = {}; now = undefined; pick = undefined; comparing = false;
  changed(true);
  pen.info();
  if (hasCanvas()) requestAnimationFrame(first);
}
/** 画像のファイルを読む。大きすぎるものは、縮めて PNG か JPEG にする */
async function readPicture(f: File): Promise<{ data: Uint8Array; ext: string }> {
  const read = await readImage(f), was = /\.([^.]+)$/.exec(f.name)?.[1]?.toLowerCase();
  return f.size < 3_000_000 && was ? { data: await bytes(f), ext: was } : { data: read.data, ext: read.ext === "jpeg" ? "jpg" : read.ext };
}
const split_ = (name: string) => { const ext = /\.[^.]+$/.exec(name)?.[0] ?? ""; return { stem: name.slice(0, name.length - ext.length), ext: ext.slice(1) }; };
/** ほかの画像と重ならない名前。中身も同じなら、同じ名前のままにする */
function freeName(name: string, all: typeof images, data: Uint8Array): string {
  const { stem, ext } = split_(name);
  let out = name;
  for (let n = 2; all[out] && !sameBytes(all[out]!, data); n++) out = `${stem}-${n}.${ext}`;
  return out;
}
/** 原稿の画像を足す。put はカーソルの所に書き込む、list は一覧に足すだけ、fill は原稿に書いてある名前に合わせる、with は .md と一緒に開いた分 */
async function addImages(files: File[], how: "put" | "list" | "fill" | "with"): Promise<void> {
  if (how === "list" && !narrow.matches) unfold("assets", true); // 左の一覧で、足したことが見えるように
  const mine = kept, added: string[] = [], listed: string[] = [], failed: string[] = [], next = { ...images }, wanted = new Set(pictures(text()).map(nameOf));
  let count = 0;
  for (const f of files) {
    let name = nameOf(f.name) || "image.png", read: Awaited<ReturnType<typeof readPicture>>;
    try { read = await readPicture(f); } catch { failed.push(f.name); continue; }
    if (!wanted.has(name) || (how === "list" && next[name])) {
      const { stem, ext } = split_(name);
      if (!ext || !sameKind(ext, read.ext)) name = `${ext ? stem : name}.${read.ext}`;
      if (how === "put" || how === "list") { // 書き込む名前に使えない文字を除き、同じ名前の別の画像とは分ける
        name = name.replace(/[\s()<>%#?\[\]]+/g, "-").replace(/^-+|-+(?=\.[^.]+$)/g, "");
        name = freeName(/^\./.test(name) ? `image${name}` : name, next, read.data);
      }
      if (how === "put") added.push(`![${split_(name).stem}](images/${inLink(name)})`);
    }
    next[name] = read.data; count++; listed.push(name);
  }
  if (mine !== kept) return; // 読む間に、ほかのものを開いた
  images = count ? next : images;
  if (added.length) { if (!hasPen()) setView("split"); pen.put(added.join("\n\n")); }
  else if (count) { if (how === "with") last = snap(); else record(true); draw(); later(); } // 一緒に開いた分は、.md を開いたのと合わせて1回で戻す
  const bad = failed.length ? `${failed.join("、")} は、画像として読み込めません` : "";
  if (how === "list" && count) return say(`${bad && `${bad}。`}${listed.length > 1 ? `画像 ${listed.length} 個` : listed[0]}をアセットに追加しました。原稿には「挿入」で入れられます`, "file", 8000, aside === "assets" ? undefined : ["アセットを開く", () => showAsset(listed[0])]);
  if (how !== "with" || bad) say(bad ? `${bad}${count ? `。ほかの ${count} 個は読み込みました` : ""}` : added.length ? "画像を原稿に追加しました" : `画像を ${count} 個読み込みました`);
}
const sameKind = (a: string, b: string) => { const k = (x: string) => x.toLowerCase().replace(/^(jpeg|jfif|jpe)$/, "jpg"); return k(a) === k(b); };
/** 画像の中身を入れ替える。種類が変わるときは、名前の最後と、原稿の書き方も合わせる */
async function swapImage(name: string, file: File): Promise<void> {
  const mine = kept, had = Boolean(images[name]);
  let read: Awaited<ReturnType<typeof readPicture>>;
  try { read = await readPicture(file); } catch { return say(`${file.name} は、画像として読み込めません`); }
  if (mine !== kept) return;
  const { stem, ext } = split_(name), next = { ...images }, same = sameKind(ext, read.ext), to = same ? name : freeName(`${stem}.${read.ext}`, next, read.data);
  next[to] = read.data;
  if (!same) {
    if (own !== undefined) own = renamePicture(own, name, to);
    if (!(before?.own && pictures(before.own).some((p) => nameOf(p) === name))) delete next[name]; // 前の原稿に戻したときに要る分は残す
  }
  images = next;
  pen.set(text());
  changed(true);
  say(`${name} を${had ? "差し替えました" : "読み込みました"}${same ? "" : `。画像の形式に合わせて、名前を ${to} に変えました`}`, "file", 8000, ["元に戻す", () => back(undo, redo)]);
}
function dropImages(names: string[]): void {
  const old = names.map((n) => [n, images[n]!] as const);
  images = Object.fromEntries(Object.entries(images).filter(([n]) => !names.includes(n)));
  changed(true);
  say(names.length > 1 ? `使っていない画像を ${names.length} 個削除しました` : `${names[0]} を削除しました`, "file", 8000, ["元に戻す", () => { images = { ...Object.fromEntries(old), ...images }; changed(true); }]);
}
function insertImage(name: string): void {
  const path = pictures(text()).find((p) => nameOf(p) === name) ?? `images/${inLink(name)}`;
  if (!hasPen()) setView("split"); else if (narrow.matches) { aside = sheetOpen = undefined; draw(); }
  pen.put(`![${split_(name).stem.replace(/[\[\]]/g, "")}](${path})`);
  say(`${name} を原稿に挿入しました`);
}
const sameBytes = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((x, i) => x === b[i]);
/** Excel に入れられる形の画像。SVG や WebP は PNG にする */
const ready = new WeakMap<Uint8Array, Promise<Uint8Array>>();
function imageOf(path: string): Promise<Uint8Array> {
  const name = nameOf(path), data = images[name];
  if (!data) return imageBox(path);
  let made = ready.get(data);
  if (!made) {
    const type = ({ svg: "image/svg+xml", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp", avif: "image/avif", bmp: "image/bmp" } as Record<string, string>)[/\.([^.]+)$/.exec(name)?.[1]?.toLowerCase() ?? ""] ?? "image/png";
    ready.set(data, made = readImage(new File([data as BlobPart], name, { type })).then((x) => x.data, () => imageBox(path)));
  }
  return made;
}

// ---- ドラフトを残す

/** 今のドラフト。form は、もう保存してある様式。fresh はまだ直していない、lost は保存できていない */
let kept: { id: string; entry?: keep.Entry; form?: Form; images?: typeof images; state: "fresh" | "saved" | "lost"; why?: string; apart?: boolean } | undefined;
let dirty = false, wait = 0, jobs = 0, writing: Promise<void> = Promise.resolve();

/** 直したあとに呼ぶ。続けて直している間も、少しずつ書く */
function keepSoon(): void {
  dirty = true;
  wait ||= setTimeout(() => void flush(), 400) as unknown as number;
}
const draftNow = (): Draft => { const { images: pics, ...rest } = last; return { ...rest, source, ...PLACE(), ...(doc && { doc }), ...(before && { before }), ...(Object.keys(pics).length > 0 && { images: pics }) }; };
/** 書いていない分があれば、いま書く。閉じる前、入口に戻る前、ほかのものを開く前にも呼ぶ */
function flush(): Promise<void> {
  clearTimeout(wait); wait = 0;
  const k = kept;
  if (!dirty || !k) return writing;
  dirty = false; jobs++;
  const s = last, pics = last.images, name = nameNow(), draft = draftNow();
  return writing = writing.then(async () => {
    try {
      const { entry, apart } = await keep.put(k.id, name, draft, k.entry?.mark, { form: k.form === s.form, images: k.images === pics });
      Object.assign(k, { id: entry.id, entry, form: s.form, images: pics, state: "saved", apart: k.apart || apart });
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
  const name = `${baseNow()}-draft.zip`, mine = last;
  try {
    await save(name, toFile(draftNow()), "application/zip");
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
  const open = here && h("li", {}, h("div", {}, h("strong", {}, nameNow()), h("small", {}, `${source}。${kept!.state === "fresh" ? "まだ編集していません" : "保存できていません。新規作成すると失われます"}`)),
    h("div", { className: "row" }, h("button", { type: "button", className: "button primary", onclick: () => go(true) }, "ドラフトに戻る")));
  box.hidden = !list.length && !here;
  box.replaceChildren(h("h2", {}, "ドラフト"), h("ul", {}, open, list.map(row)));
  $("gone").textContent = "";
  $("keep-off").hidden = !off;
}
function forget(): void {
  clearTimeout(timer); clearTimeout(wait); count++; wait = 0;
  dirty = false; kept = undefined; undo.length = redo.length = 0; result = undefined; charts.forget();
  form = { sheets: [] }; own = before = undefined; images = {}; pen.set(""); // インポートした様式と原稿を、メモリーにも残さない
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

/** images は、変えるたびに新しい入れ物にするので、そのまま覚える */
interface Snap { form: Form; plan: Plan; manual: typeof manual; own: string | undefined; images: typeof images }
/** 画像の中身は写さずに、決めごとを写す */
const copy = <T>(v: T): T => (v instanceof Uint8Array || typeof v !== "object" || v === null ? v : Array.isArray(v) ? v.map(copy) as T : Object.fromEntries(Object.entries(v).map(([k, x]) => [k, copy(x)])) as T);
const snap = (): Snap => ({ form, plan: copy(plan), manual: { ...manual }, own, images });
const undo: Snap[] = [], redo: Snap[] = [];
let last: Snap, recorded = 0, began = 0;
/** 直す前の形を覚える。続けて直している間は、1回にまとめる */
function record(alone: boolean): void {
  const t = Date.now();
  if (alone || t - recorded > 700 || t - began > 3000) { undo.push(last); began = t; if (undo.length > 100) undo.shift(); }
  recorded = t; last = snap(); redo.length = 0;
}
function back(from: Snap[], to: Snap[]): void {
  const s = from.pop();
  if (!s) return;
  to.push(last); last = s; recorded = 0;
  ({ form, own, images } = s); plan = copy(s.plan); manual = { ...s.manual };
  settle();
  pen.set(text());
  draw(); later();
}
/** 無くなったものは、選んだままにしない */
function settle(): void {
  const gone = (id: string) => (/^\d+\//.test(id) ? !itemOf({ form, plan }, id) : !plan.parts.some((p) => p.id === id));
  also = isPart(now) ? also.filter((id) => id !== now && !gone(id) && sheetOf(plan, id) === sheetOf(plan, now!)) : [];
  if (isPart(now) && gone(now) && also.length) now = also.shift();
  if (now && (/^p\d/.test(now) ? !plan.parts.some((p) => p.id === now) : /^\d+\//.test(now) ? !itemOf({ form, plan }, now) : now.startsWith("sheet:") && !hasOriginal(plan))) now = undefined;
  if (now?.startsWith("bars:") && !isReserved(now.slice(5)) && !places(text()).some((p) => p.name === now!.slice(5)) && !looksOf(plan)[now.slice(5)]) now = undefined;
  const name = sectionOf(now);
  if (name !== undefined && !isReserved(name)) { // 追加を取り消して無くなったページは、選んだままにしない
    const left = places(text()).filter((p) => p.name === name).length;
    if (left) nth = Math.min(nth, left - 1); else { now = undefined; if (hasCanvas()) whenBuilt(first); }
  }
}

// ---- 作り直す

let timer = 0, count = 0, edits = 0, built = -1, took = 0;
/** 直したあとに呼ぶ。redraw を付けると、右の欄も作り直す。続けて直している間は待つ */
function changed(redraw = false): void {
  record(redraw);
  if (redraw) draw(); else { drawCanvas(); drawTree(); drawTools(); }
  later();
}
/** 作り直しに時間のかかる長い原稿では、打つのを止めるまで長めに待つ */
function later(save = true): void {
  edits++;
  if (save) keepSoon();
  clearTimeout(timer);
  timer = setTimeout(() => void make(), Math.max(250, Math.min(2000, took * 1.5))) as unknown as number;
}
/** いまの原稿と見た目で作った Excel。作り直しを待っている途中なら、終わらせてから返す */
async function finished(): Promise<Result> {
  while (built !== edits) { clearTimeout(timer); await make(); }
  if (!result) throw new Error(`変換できないところがあります。${error}`);
  if (!result.xlsx) throw new Error(result.broken[0]?.split("\n")[0] ?? "図を描けませんでした");
  return result;
}
const charts = figures();
let cautions: string[] = []; // 変換の注意。変換できなかったときも、止まる前に出た分が残る
const QUICK = 150; // この時間(ms)で描ける図なら、描き終わりを待って一度に見せる
/** 変換して見せる。図を描くのに時間がかかるときは、先にほかの部分を見せ、描き終わったらもう一度変換する */
async function make(): Promise<void> {
  const mine = ++count, live = () => mine === count, at = edits;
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
    const from = performance.now(), warnings: string[] = [];
    try {
      if (own !== undefined) tidyLooks(plan, own);
      const kit = build(form, plan), { history, toc } = plan.look, covered = plan.cover >= 0;
      const text = own ?? kit.sample, box: { figs?: Taken } = {};
      const xlsx = await convert(text, {
        theme: "theme.yaml", onWarning: (m) => { if (!byStudio(m)) warnings.push(m); }, versionMismatch: "warn", // ここでは版を選べない
        loadFile: async (path) => {
          if (path.endsWith("theme.yaml")) return strToU8(kit.theme);
          if (path.endsWith(TEMPLATE)) return kit.template;
          // テスト結果(CTRF)はここでは読まない。仮の画像を返すと JSON として読めずに止まるので、ないことにする
          if (/\.json$/i.test(path)) throw Object.assign(new Error(path), { code: "ENOENT" });
          return imageOf(path);
        },
        renderDiagrams: async (sources, theme) => { box.figs = await ask(sources, theme); return box.figs.diagrams; },
      });
      if (!live()) return;
      figs = box.figs;
      const sheets = readSheets(xlsx), cover = covered ? sheets.shift() : undefined;
      const kinds = sheets.map((s) => (history.use && s.name === history.label ? "history" : toc.use && s.name === toc.label ? "toc" : "body"));
      const froms = match(sheets.map((s) => s.name), kinds, text);
      const bodies = sheets.flatMap((s, i) => (kinds[i] === "body" ? [{ s, rows: frameFor(plan, froms[i]?.name)?.rows ?? 0 }] : []));
      const found = regions(bodies.map((b) => b.s), text, bodies.map((b) => b.rows));
      result = { kit, xlsx: figs?.waiting || figs?.broken.length ? undefined : xlsx, warnings, broken: figs?.broken ?? [] };
      shown = { cover, sheets: sheets.map((s, i) => ({ sheet: onPage(s), kind: kinds[i]!, zones: kinds[i] === "body" ? found.shift()! : [], ...(froms[i] && { from: froms[i] }) })) };
      error = "";
    } catch (e) {
      if (!live()) return;
      if (!(e instanceof Error) || e.name === "TypeError") console.error(e);
      result = figs = undefined;
      error = e instanceof Error ? e.message : String(e);
    }
    cautions = warnings;
    if (!figs?.waiting) built = at;
    if (own === undefined && result) pen.set(result.kit.sample);
    drawCanvas(); drawTree(); drawTrouble(); syncYaml(); pen.info(); pen.notes(notes());
    const on = document.activeElement;
    if (!(on && $("side").contains(on) && /^(INPUT|TEXTAREA|SELECT)$/.test(on.tagName))) drawSide(); // 書いている途中の欄は作り直さない
    if (arrive) { arrive = false; first(); } else if (on?.id === "md" && edits === at) follow(pen.line);
    took = performance.now() - from;
  } while (figs?.waiting);
}
/** できたシートが、原稿のどのセクションのものか。原稿の順に、題と同じ名前のシートを探す */
function match(names: string[], kind: string[], md: string): ({ name: string; at: number } | undefined)[] {
  const out: ({ name: string; at: number } | undefined)[] = names.map(() => undefined), count: Record<string, number> = {}, flat = (s: string) => s.normalize("NFKC").replace(/[\s\\/?*[\]:'`_]/g, "");
  let here = 0;
  for (const p of places(md)) {
    if (p.name === "toc" || p.name === "revisions") continue;
    const at = count[p.name] = (count[p.name] ?? -1) + 1, want = flat(p.head?.text ?? plan.sections?.[p.name]?.title ?? p.name).slice(0, 24);
    const i = names.findIndex((n, i) => i >= here && kind[i] === "body" && flat(n).includes(want));
    if (i >= 0) { out[i] = { name: p.name, at }; here = i + 1; }
  }
  return out;
}
const lineIn = (message: string) => { const n = /(\d+) 行目/.exec(message)?.[1]; return n === undefined ? undefined : Number(n) - 1; };
/** 原稿の欄の下に出す、確認すること */
function notes(): Note[] {
  const lines = text().split("\n");
  return [
    ...(error ? [{ text: error, line: lineIn(error) }] : []), ...cautions.map((w): Note => { const keys = looseIn(w); return { text: w, line: lineIn(w), ...(keys.length && { act: ["variables に移す", () => tidyFront(keys)] }) }; }),
    ...pictures(text()).filter((p) => !images[nameOf(p)]).map((p): Note => { const line = lines.findIndex((l) => l.includes(p)); return { text: `画像 ${nameOf(p)} を読み込んでいません`, ...(line >= 0 && { line }), act: ["画像を選ぶ", () => pickPictures((f) => void addImages(f, "fill"))] }; }),
    ...(result?.broken ?? []).map((w) => ({ text: w.split("\n")[0]!, line: lineIn(w) })),
  ];
}

// ---- 原稿と、表示の切り替え

type View = "write" | "split" | "canvas";
let view: View = "canvas", small: "write" | "canvas" = "canvas"; // small は、狭い画面で出しているほう
let panelOn = (wish("panel") ?? (innerWidth >= 1280 ? "on" : "off")) === "on";
const viewNow = (): View => (narrow.matches ? small : view);
const hasPen = () => viewNow() !== "canvas", hasCanvas = () => viewNow() !== "write";
function setView(v: View): void {
  const from = viewNow();
  if (narrow.matches) { small = v === "canvas" ? "canvas" : "write"; sheetOpen = undefined; } else { view = v; if (doc) wish("view", v); }
  if (aside === "export" || narrow.matches) aside = undefined;
  tool = undefined; kitOpen = false;
  if (pick && !hasCanvas()) endPick();
  draw();
  if (from === viewNow() || !hasCanvas() || arrive) return;
  requestAnimationFrame(() => { tuck(); if (from !== "canvas") follow(pen.line); });
}
/** 狭くなって、はみ出したページを収め直す */
function tuck(): void {
  const r = desk.room(), { cam } = desk, mid = (r.x + r.width / 2 - cam.x) / cam.k, far = (c: Card) => Math.max(c.box.x - mid, mid - c.box.x - c.box.width, 0);
  const c = [...cards].sort((a, b) => far(a) - far(b))[0];
  if (c && !waiting && c.leaf.width * cam.k > r.width) desk.show({ ...whole(c), height: Math.min(c.leaf.height, c.leaf.width) }, "fit", false);
}
const mdPicker = $("md-picker") as HTMLInputElement, picturePicker = $("pictures") as HTMLInputElement;
let picked: (files: File[]) => void; // 選んだ画像の行き先
function pickPictures(then: typeof picked, many = true): void { picked = then; picturePicker.multiple = many; picturePicker.click(); }
const pen = writer($("writer"), {
  input(next, alone) {
    own = next;
    record(alone);
    const name = $("name") as HTMLInputElement;
    if (doc && document.activeElement !== name) name.value = nameNow();
    drawTools();
    later();
  },
  caret: (line) => follow(line),
  undo: (again) => (again ? back(redo, undo) : back(undo, redo)),
  images: (files) => void addImages(files, "put"),
  pickImages: () => pickPictures((f) => void addImages(f, "put")),
  openFile: () => mdPicker.click(),
  openAssets: () => show("assets"),
  openSections: () => show("sections"),
  info: () => ({ keys: placeholders(form, plan), columns: columns() }),
});
for (const input of [mdPicker, picturePicker]) input.addEventListener("change", () => {
  const files = [...input.files ?? []];
  input.value = "";
  if (input === mdPicker) void openFiles(files); else if (files.length) picked(files);
});
/** 原稿を出して、その行へ動かす。場所を選ばないときは、出すだけ */
function toText(line?: number, focus = false): void {
  if (!hasPen()) setView("split");
  if (line !== undefined) pen.go(line, focus);
}
function toInfo(): void { if (!hasPen()) setView("split"); pen.openInfo(true); }

/** 書いている行が、できあがりのどこかを、キャンバスで示す */
let following: Box | undefined;
function follow(line: number): void {
  if (!shown || !hasPen() || !hasCanvas()) return;
  const md = text(), lines = md.split("\n"), on = (c: Card, b: Box) => ({ x: c.box.x + b.x, y: c.box.y + b.y, width: b.width, height: b.height });
  following = undefined;
  if (kinds(lines)[line] === "front") {
    const at = lines.findIndex((l) => /^revisions\s*:/.test(l)), c = (at >= 0 && line >= at && cards.find((c) => c.key === "history")) || cards.find((c) => c.key === "cover");
    if (c) desk.show({ ...c.box, height: Math.min(c.box.height, desk.room().height / desk.cam.k * 0.8) }, "see");
  } else {
    const list = cards.filter((c) => c.key.startsWith("body:")).flatMap((c) => c.zones.map((z) => ({ c, z }))), at = placeOf(md, list.map((x) => x.z), line), hit = at && list[at.zone];
    if (hit) {
      const row = at.row === undefined ? undefined : hit.z.rows[at.row];
      following = on(hit.c, row ? { ...hit.z.box, y: row.y, height: row.height } : hit.z.box);
      desk.show({ ...following, height: Math.min(following.height, desk.room().height / desk.cam.k * 0.6) }, "see");
    }
  }
  drawMark();
}
function drawMark(): void {
  world.querySelector(".mark")?.remove();
  if (!following || !hasPen()) return;
  const el = h("div", { className: "mark" });
  Object.assign(el.style, { left: `${following.x}px`, top: `${following.y}px`, width: `${following.width}px`, height: `${following.height}px` });
  world.append(el);
}

// ---- キャンバスを並べる

interface Card {
  key: string; title: string; pick: Picked; box: Box; el: HTMLElement;
  /** 余白まで入れた用紙と、その余白に出る文字の帯。box の左上からの位置 */
  leaf: Box; header: Box; footer: Box;
  sheet: Laid & Pick<FormSheet, "rowPx">;
  /** パーツを置けるところ。high は、置ける高さ */
  edit?: { view: Composed; index: number; high: number };
  zones: Region[];
  /** 比較する相手の、元の様式のシート */
  before?: number;
  /** 名前付きセクションのページなら、その名前と、同じ名前のうちの何番目か */
  from?: { name: string; at: number };
  /** ヘッダーフッターを決めているセクション。ほかの章なら undefined */
  band?: string;
  /** 各ページの上の枠の、シートと高さ。直す所は、そのうちの1つのカードに重ねる */
  top?: { sheet: number; high: number };
  /** 用紙の上と下に印刷する文字 */
  bars?: { header: Bar; footer: Bar };
}
let cards: Card[] = [], onSide = "";
const GAP = 88; // 元の様式の段との間は、縮めても名前が上の用紙に重ならないよう、2倍空ける
const papers = new WeakMap<object, HTMLElement>();
function paperOf(s: TemplateSheet | FormSheet): HTMLElement {
  let el = papers.get(s);
  if (!el) papers.set(s, el = paper(onPage(s)));
  return el;
}
const isZone = (id: Picked): boolean => id !== undefined && /^(?:look:)?(?:h[1-3]|table|body)(?::|$)/.test(id);
/** 選んでいるもののセクション名。デフォルトやパーツなら undefined */
const sectionOf = (id: Picked): string | undefined => /^(?:section|look:\w+):([^]*)$/.exec(id ?? "")?.[1];
/** セクションを選ぶときの id。変更履歴と目次は、原稿に書かなくてもあるので、別に持つ */
const pickOf = (name: string): string => (name === "toc" ? "toc" : name === "revisions" ? "history" : `section:${name}`);
/** キャンバスで押した見出しや表の id。名前付きセクションの中なら、そのセクションのもの */
const zoneId = (c: Card, z: Region): string => (c.from ? `look:${z.what}:${c.from.name}` : z.what);
const zones = () => cards.flatMap((c) => c.zones.map((z, i) => ({ c, z, key: `${c.key}/${i}`, id: zoneId(c, z) })));
/** 選んだページとして囲むカード。変更履歴と目次のデザインは、ページごと囲む */
const framed_ = (id: Picked): Picked => { const n = sectionOf(id); return n !== undefined && (isReserved(n) || !zones().some((x) => x.id === id)) ? pickOf(n) : id; };

const world = $("world"), canvas = $("canvas");
const desk = board(canvas, world, {
  view: () => { drawRulers(); drawZoom(); },
  blocked: (e) => {
    if (tool || (e.shiftKey && !narrow.matches)) return true;
    const t = e.target as Element, spot = t.closest(".spot");
    return Boolean(t.closest("textarea") || (spot && (e.pointerType === "mouse" || spot.classList.contains("is-now"))));
  },
}, () => (narrow.matches ? { left: 0, top: 0, bottom: 0 } : { left: 24, top: 22, bottom: 76 }));

const printed = (s: { header?: string; footer?: string } | undefined): Card["bars"] => ({ header: readBar(s?.header), footer: readBar(s?.footer) });
function makeCards(): Card[] {
  const out: Card[] = [], look = plan.look, show = seen();
  const add = (c: Omit<Card, "box" | "zones" | "leaf" | "header" | "footer"> & { zones?: Region[]; height?: number }) => {
    const box = { x: 0, y: 0, width: sum(c.sheet.colPx), height: c.height ?? sum(c.sheet.rowPx) };
    out.push({ zones: [], ...c, box, ...leafOf(c.sheet, box), ...(c.height !== undefined && { leaf: { ...box } }) });
  };
  const edits = new Map<number, NonNullable<Card["edit"]>>();
  const editOf = (sheet: number, rows: number) => {
    let e = edits.get(sheet);
    if (!e) { const view = compose(form, show, sheet); edits.set(sheet, e = { view, index: sheet, high: starts(view.sheet.rowPx)[rows] ?? 0 }); }
    return e;
  };
  if (plan.cover >= 0) {
    const view = compose(form, onCover(show), plan.cover), top = modeOf(plan, "cover") === "default" && plan.base ? frameFor(plan, undefined) : undefined;
    view.spots = view.spots.filter((s) => !s.id.endsWith("@cover")); // 継承した枠は、表紙では動かさない
    add({ key: "cover", title: "表紙", pick: "cover", el: view.el, sheet: view.sheet, edit: { view, index: plan.cover, high: view.height }, before: plan.cover, band: "cover", bars: printed(shown?.cover), ...(top && { top: { sheet: top.sheet, high: editOf(top.sheet, top.rows).high } }) });
  }
  const list = (shown?.sheets ?? []).filter((s) => (s.kind === "history" ? look.history.use : s.kind === "toc" ? look.toc.use : true)).map((s) => {
    const band = s.kind === "history" ? "revisions" : s.kind === "toc" ? "toc" : s.from?.name, f = frameFor(plan, band);
    return { ...s, band, frame: f && editOf(f.sheet, f.rows) };
  });
  const fits = (s: (typeof list)[number]) => { const a = s.sheet.colPx, b = s.frame!.view.sheet.colPx; return a.length === b.length && a.every((w, i) => Math.abs(w - b[i]!) < 1); };
  // 枠を直す所は、その枠を使うページのうちの1つに重ねる。デフォルトの枠なら、なるべくほかの章のページに
  const hosts = new Map<number, (typeof list)[number]>();
  for (const s of [...list.filter((s) => s.band === undefined), ...list]) if (s.frame && !hosts.has(s.frame.index)) hosts.set(s.frame.index, s);
  const find = (re: RegExp) => { const i = form.sheets.findIndex((s, i) => re.test(s.name) && i !== plan.cover && i !== plan.body && !isBandSheet(plan, i)); return i < 0 || !hasOriginal(plan) ? undefined : i; };
  for (const s of list) {
    const host = s.frame && hosts.get(s.frame.index) === s, within = host && fits(s), main = host && s.frame!.index === plan.body;
    if (host && !within) {
      const f = s.frame!, lid = h("div", { className: "lid" }, f.view.el), pick = bandPick(plan, main ? undefined : s.band);
      add({ key: `frame:${f.index}`, title: main ? "ヘッダーフッター" : `ヘッダーフッター: ${s.sheet.name}`, pick, el: lid, sheet: f.view.sheet, edit: f, height: f.high, ...(main && { before: plan.body }) });
    }
    add({ key: s.kind === "body" ? `body:${list.filter((x) => x.kind === "body").indexOf(s)}` : s.kind, title: s.sheet.name, pick: s.from ? `section:${s.from.name}` : s.kind === "body" ? "default" : s.kind, ...(s.from && { from: s.from }), el: paperOf(s.sheet), sheet: s.sheet, zones: s.zones,
      bars: printed(s.sheet), ...(s.band !== undefined && { band: s.band }), ...(s.frame && { top: { sheet: s.frame.index, high: s.frame.high } }),
      ...(within && { edit: s.frame }), before: s.kind === "history" ? find(/(改訂|変更|改定|更新)履歴/) : s.kind === "toc" ? find(/目次/) : within && main && hasOriginal(plan) ? plan.body : undefined });
  }
  return out;
}
/** template.xlsx の中身を、そのまま見せている間か。左の一覧で選ぶ */
const rawNow = () => aside === "template" && Boolean(result);
let spotBack: { x: number; y: number; k: number } | undefined; // 素のテンプレートを見せる前に、見ていた所
function drawRaw(): void {
  const roles = rolesOf(plan, text());
  let x = 0;
  cards = rawSheets(result!.kit).map((raw, i) => {
    const s = onPage(raw), box = { x: 0, y: 0, width: sum(s.colPx), height: sum(s.rowPx) };
    const c: Card = { key: `raw:${i}`, title: s.name === roles[i] ? s.name : `${s.name}（${roles[i] ?? ""}）`, pick: undefined, box, ...leafOf(s, box), el: paperOf(raw), sheet: s, zones: [], bars: printed(raw) };
    c.box.x = x - c.leaf.x; c.box.y = -c.leaf.y; x += c.leaf.width + GAP;
    return c;
  });
  world.replaceChildren(...cards.map((c, i) => {
    const el = drawCard(c);
    el.classList.add("is-raw");
    for (const x of el.querySelectorAll(".is-now")) x.classList.remove("is-now", "is-many");
    el.addEventListener("click", (e) => { e.stopPropagation(); if ((e.target as Element).closest(".card-name")) api.showRaw(i); }, true); // 見るだけ。押しても、編集には移らない
    return el;
  }));
  world.classList.remove("is-taken");
  drawRulers();
}
/** 素のテンプレートを、キャンバスに出す */
function openRaw(): void {
  if (aside === "template") return api.close();
  inline?.done();
  if (pick) endPick();
  tool = undefined; asset = undefined;
  if (!hasCanvas()) setView(narrow.matches ? "canvas" : "split");
  spotBack = { ...desk.cam };
  aside = "template";
  if (narrow.matches) sheetOpen = undefined;
  draw();
  requestAnimationFrame(fitAll);
}
/** キャンバスを描く。動かしている途中と、キャンバスの上で文字を直している途中は、そのままにする */
function drawCanvas(): void {
  if (dragging() || inline || $("work").hidden || !hasCanvas()) return;
  if (rawNow()) return drawRaw();
  const held = (document.activeElement as HTMLElement | null)?.closest<HTMLElement>("#world [data-id]")?.dataset.id;
  cards = makeCards();
  const both = comparing && hasOriginal(plan), after = Math.max(0, ...cards.map((c) => c.leaf.height));
  const rest = both ? form.sheets.map((_, i) => i).filter((i) => !isBandSheet(plan, i) && !cards.some((c) => c.before === i)) : [];
  const old = (i: number): Card => {
    const s = onPage(form.sheets[i]!), box = { x: 0, y: 0, width: sum(s.colPx), height: sum(s.rowPx) };
    return { key: `old:${i}`, title: `元の様式: ${s.name}`, pick: `sheet:${i}`, box, ...leafOf(s, box), el: paperOf(form.sheets[i]!), sheet: s, zones: [], bars: printed(s) };
  };
  const put = (c: Card, x: number, y: number) => { c.box.x = x - c.leaf.x; c.box.y = y - c.leaf.y; }; // 用紙の左上を、そろえて置く
  let x = 0;
  const olds: Card[] = [];
  for (const c of cards) {
    const mate = both && c.before !== undefined ? old(c.before) : undefined;
    put(c, x, 0);
    if (mate) { put(mate, x, after + GAP * 2); olds.push(mate); }
    x += Math.max(c.leaf.width, mate?.leaf.width ?? 0) + GAP;
  }
  for (const i of rest) { const c = old(i); put(c, x, after + GAP * 2); olds.push(c); x += c.leaf.width + GAP; }
  cards.push(...olds);
  world.replaceChildren(...cards.map(drawCard));
  if (held) world.querySelector<HTMLElement>(`[data-id="${CSS.escape(held)}"]`)?.focus({ preventScroll: true });
  drawMark();
  world.classList.toggle("is-taken", !plan.base); // インポートした様式では、変数の決まったセルに薄く色を付ける
  drawRulers();
}
function drawCard(c: Card): HTMLElement {
  const { edit } = c, lidded = edit && c.key !== "cover" && !c.key.startsWith("frame:"), pickBar = bandPick(plan, c.band), chosen = now === pickBar || (c.band !== undefined && now === `bars:${c.band}`); // ページの上に、直せる枠を重ねる
  const leaf = h("div", { className: "leaf" }), was = c.key.startsWith("old:");
  const el = h("div", { className: `card${now !== undefined && c.pick === framed_(now) ? (c.from && c.from.at !== nth ? " is-same" : " is-now") : ""}`, "data-key": c.key }, leaf,
    h("button", { type: "button", className: "card-name", onclick: () => { if (c.from) { nth = c.from.at; choose(c.pick); const p = places(text()).filter((p) => p.name === c.from!.name)[nth]; if (p && hasPen()) toText(p.from); } else choose(c.pick); } }, c.title, c.from && h("small", {}, "セクション"), !c.from && c.pick === "default" && h("small", {}, "デフォルト")), h("div", { className: "sheet-box" }, c.el));
  Object.assign(el.style, { left: `${c.box.x}px`, top: `${c.box.y}px`, width: `${c.box.width}px`, height: `${c.box.height}px` });
  const at = (b: HTMLElement, box: Box) => Object.assign(b.style, { left: `${box.x}px`, top: `${box.y}px`, width: `${box.width}px`, height: `${box.height}px` });
  at(leaf, c.leaf);
  Object.assign((el.querySelector(".card-name") as HTMLElement).style, { left: `${c.leaf.x}px`, bottom: `calc(100% + ${-c.leaf.y}px)` });
  c.zones.forEach((z, i) => {
    const key = `${c.key}/${i}`, id = zoneId(c, z), b = h("button", { type: "button", tabIndex: -1, "data-id": key, className: `zone${now === id ? " is-now" : ""}${anchor === key && now === id ? " is-anchor" : ""}`, "aria-label": `${DESIGNS[z.what]}: ${z.text}`, onclick: (e: MouseEvent) => {
      const y = desk.at(e).y - c.box.y, row = e.detail ? z.rows.find((r) => y >= r.y && y < r.y + r.height) : undefined;
      anchor = key; following = undefined;
      if (c.from) nth = c.from.at;
      choose(id);
      if (hasPen() || e.detail > 1) toText(lineOf(text(), z, row?.text ?? ""), e.detail > 1); // 続けて2回押すと、そこから書ける
    } }, h("b", {}, DESIGNS[z.what]));
    at(b, z.box); el.append(b);
  });
  const label = pickBar === "frame" && c.band !== undefined ? "ヘッダーフッター（継承）" : "ヘッダーフッター";
  if (c.top && c.top.high && !lidded) { // 枠を重ねていないページ。押すと、ヘッダーフッターを選ぶ
    const b = h("button", { type: "button", tabIndex: -1, className: `zone${chosen ? " is-now" : ""}`, "aria-label": label, onclick: () => choose(pickBar) }, h("b", {}, label));
    at(b, { x: 0, y: 0, width: c.box.width, height: c.top.high }); el.append(b);
  }
  if (c.bars) for (const where of ["header", "footer"] as const) { // 印刷するときに、用紙の余白に入る文字
    const bar = c.bars[where], said = (["left", "center", "right"] as const).map((k) => bar[k].replaceAll("{{page}}", "1").replaceAll("{{pages}}", "n"));
    if (!said.some(Boolean)) continue;
    const b = h("button", { type: "button", tabIndex: -1, className: `print is-${where}${chosen && !was ? " is-now" : ""}`, title: `${where === "header" ? "ヘッダー" : "フッター"}（印刷時に、用紙の${where === "header" ? "上" : "下"}に出力）`, "aria-label": `${where === "header" ? "ヘッダー" : "フッター"}: ${said.filter(Boolean).join("、")}`, onclick: () => choose(was ? c.pick : pickBar) }, said.map((t) => h("span", {}, t)));
    at(b, c[where]); el.append(b);
  }
  if (edit) {
    if (lidded) {
      const lid = h("div", { className: `lid${chosen ? " is-now" : ""}`, title: label, onclick: () => choose(pickBar) }, edit.view.el);
      at(lid, { x: 0, y: 0, width: c.box.width, height: edit.high }); el.append(lid);
    }
    el.append(overlay(edit.view, {
      now, also: marked().slice(1), mates: (id) => mates(plan.parts, id), toggle: toggleMark, flagged: result?.kit.lost ?? [], height: edit.high, edit: write,
      choose: (id) => { const all = mates(plan.parts, id), on = marked(); return on.length > 1 && on.includes(id) ? choose(id) : choose(id, false, all.filter((x) => x !== id)); }, // グループは、まとめて選ぶ。もう一度押すと、その1つだけ
      part: (id) => plan.parts.find((p) => p.id === id) ?? lift(form, plan, id),
      moving: (b) => { moving = { ...b, x: b.x + c.box.x, y: b.y + c.box.y }; drawRulers(); },
      move: (list) => { moving = undefined; const ps = list.map(([id, b]) => Object.assign(partOf(id), b) as Part); now = ps[0]!.id; also = ps.slice(1).map((p) => p.id); changed(true); },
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
  if (isZone(id)) {
    const list = zones().filter((x) => x.id === id), at = list.find(({ key }) => key === anchor) ?? list.find(({ c }) => c.from?.at === nth) ?? list[0];
    if (at) return on(at.c, at.z.box);
  }
  if (id === "frame" || id.startsWith("bars:")) { // 上の余白の文字から、枠の下まで
    const name = id === "frame" ? undefined : id.slice(5), sheet = frameFor(plan, name)?.sheet, mine = cards.filter((c) => c.bars && (name === undefined ? bandPick(plan, c.band) === "frame" : c.band === name));
    const c = (name === undefined ? undefined : mine.find((c) => c.from?.at === nth) ?? mine[0]) ?? cards.find((c) => c.edit?.index === sheet && c.key !== "cover") ?? mine.find((c) => c.key !== "cover") ?? mine[0];
    const up = c?.bars && Object.values(c.bars.header).some(Boolean) ? -c.header.y : 0;
    return c && on(c, { x: 0, y: -up, width: c.box.width, height: up + (c.top?.high || (c.edit && c.key !== "cover" ? c.edit.high : 0) || 24) });
  }
  id = framed_(id);
  const c = cards.find((c) => c.pick === id && (!c.from || c.from.at === nth)) ?? cards.find((c) => c.pick === id);
  return c && { ...c.box };
}
/** 余白まで入れた用紙の範囲 */
function whole(c: Card): Box { return { ...c.leaf, x: c.box.x + c.leaf.x, y: c.box.y + c.leaf.y }; }
/** 見えていなければ、見える所へ動かす。ページは、上の端が見えるようにする */
function reveal(id: Picked): void {
  const b = boxOf(id);
  if (!b) return;
  const page = isZone(id) ? undefined : cards.find((c) => c.box.x === b.x && c.box.y === b.y && c.box.width === b.width), bars = id === "frame" || id?.startsWith("bars:"), name = page || bars ? 26 / desk.cam.k : 0; // ページの名前が、目盛りに隠れないようにする
  const all = page ? whole(page) : b;
  desk.show({ ...all, y: all.y - name, height: Math.min(all.height, page ? desk.room().height / desk.cam.k * 0.8 : Infinity) + name }, "see");
}
/** 最初のページを、全体が見える大きさにする。キャンバスを出していなければ、出したときに行う */
let waiting = false;
function first(): void {
  waiting = !canvas.clientWidth;
  const c = cards[0];
  if (c) desk.show(narrow.matches ? { ...whole(c), height: Math.min(c.leaf.height, c.leaf.width * 1.2) } : whole(c), "fit", false);
}
function fitAll(): void {
  if (!cards.length) return;
  const all = cards.map(whole), x = Math.min(...all.map((b) => b.x)), y = Math.min(...all.map((b) => b.y));
  desk.show({ x, y, width: Math.max(...all.map((b) => b.x + b.width)) - x, height: Math.max(...all.map((b) => b.y + b.height)) - y }, "fit");
}

let moving: Box | undefined, asked = 0;
function drawRulers(): void {
  cancelAnimationFrame(asked);
  asked = requestAnimationFrame(() => {
    if (narrow.matches || $("work").hidden || !hasCanvas()) return;
    const on = marked().map(boxOf).filter((b) => b !== undefined), box = moving ?? (on.length > 1 ? union(on) : boxOf(now)), { cam } = desk, r = desk.room();
    const mid = { x: (r.x + r.width / 2 - cam.x) / cam.k, y: (r.y + r.height / 2 - cam.y) / cam.k };
    const far = (c: Card) => Math.max(c.box.x - mid.x, mid.x - c.box.x - c.box.width, 0) + Math.max(c.box.y - mid.y, mid.y - c.box.y - c.box.height, 0);
    const c = (box && cards.find((c) => box.x >= c.box.x - 1 && box.x <= c.box.x + c.box.width && box.y >= c.box.y - 1 && box.y <= c.box.y + c.box.height)) ?? [...cards].sort((a, b) => far(a) - far(b))[0];
    const grid: Grid | undefined = c && { x: c.box.x, y: c.box.y, xs: starts(c.sheet.colPx), ys: starts(c.sheet.rowPx) };
    const exact = moving || (now !== undefined && !cards.some((c) => c.pick === now && !isZone(now)));
    rulers($("ruler-x") as HTMLCanvasElement, $("ruler-y") as HTMLCanvasElement, cam, grid, exact && box && grid ? { ...box, x: box.x - grid.x, y: box.y - grid.y } : undefined);
  });
}

// ---- 選ぶ、動かす、足す

/** show を付けると、キャンバスの見えるところへ動かす。一覧から選んだときに使う */
function choose(id: Picked, show = false, more: readonly string[] = []): void {
  if (show && sectionOf(id) !== undefined && sectionOf(id) !== sectionOf(now)) nth = 0;
  if (show && isZone(id) && id !== now) { const list = zones().filter((x) => x.id === id); anchor = (list.find(({ c }) => c.from?.at === nth) ?? list[0])?.key ?? ""; }
  now = id; also = [...more]; aside = undefined; menu(false);
  if (pick) endPick();
  if (id?.startsWith("sheet:")) comparing = true;
  if (show && !hasCanvas()) setView(narrow.matches ? "canvas" : "split");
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
const isPart = (id: Picked): id is string => id !== undefined && (plan.parts.some((p) => p.id === id) || /^\d+\//.test(id));
/** 選んでいるパーツの id。2つ以上のこともある */
const marked = (): string[] => (isPart(now) ? [now, ...also.filter((id) => id !== now && isPart(id) && sheetOf(plan, id) === sheetOf(plan, now!))] : []);
/** 選んでいるものを、どれも直せるパーツにして返す */
function take_(): Part[] {
  const ps = marked().map(partOf);
  now = ps[0]?.id ?? now; also = ps.slice(1).map((p) => p.id);
  return ps;
}
/** 選んでいるものに足す、外す。グループは、まとめて */
function toggleMark(id: string): void {
  const on = marked(), all = mates(plan.parts, id);
  if (!on.length || sheetOf(plan, id) !== sheetOf(plan, on[0]!)) return choose(id, false, all.filter((x) => x !== id));
  const [first, ...rest] = on.includes(id) ? on.filter((x) => !all.includes(x)) : [...on, ...all];
  choose(first ?? pickOfSheet(plan, sheetOf(plan, id)) ?? "cover", false, rest);
}
/** いま直しているシート。パーツか、表紙か、枠を選んでいるとき */
function sheetNow(): number {
  if (isPart(now)) return sheetOf(plan, now);
  const id = now as string | undefined;
  return id === "frame" || id?.startsWith("bars:") ? frameFor(plan, id === "frame" ? undefined : id.slice(5))?.sheet ?? -1 : plan.cover;
}
/** そのシートで選べるパーツを、囲みの中にあるものだけ選ぶ。囲みがなければ、全部 */
function within_(edit: NonNullable<Card["edit"]>, box?: Box): string[] {
  const ids = edit.view.spots.filter(({ box: b }) => !box || (b.x < box.x + box.width && b.x + b.width > box.x && b.y < box.y + box.height && b.y + b.height > box.y))
    .filter(({ box: b, hollow }) => !box || !hollow || (b.x >= box.x && b.y >= box.y && b.x + b.width <= box.x + box.width && b.y + b.height <= box.y + box.height)).map((s) => s.id); // 囲み線だけのものは、全体が入ったときだけ選ぶ
  return [...new Set(ids.flatMap((id) => mates(plan.parts, id)))];
}
/** すぐ下に、同じものを置く */
function copyMarked(): void {
  const on = marked(), list = on.map((id) => plan.parts.find((p) => p.id === id) ?? lift(form, plan, id)).filter((p) => p !== undefined);
  if (!list.length) return;
  const g = api.ground(list[0]!.sheet), step = gridStep(g.sheet), next = cloned(list, partId), { dx, dy } = shifted(next, step.x, union(next).height, g.width, g.height);
  for (const p of next) { p.x += dx; p.y += dy; }
  plan.parts.push(...next);
  choose(next[0]!.id, false, next.slice(1).map((p) => p.id)); changed(true);
}
function group(on: boolean): void {
  const ps = take_(), id = partId();
  for (const p of ps) if (on) p.group = id; else delete p.group;
  changed(true);
}
function stack(to: "front" | "back"): void {
  const ids = take_().map((p) => p.id), under = (p: Part) => p.kind === "text" && Boolean(p.back); // 背景色は、いつもいちばん下
  plan.parts = [...plan.parts.filter(under), ...restack(plan.parts.filter((p) => !under(p)), ids, to)];
  changed(true);
}
function removeAll(): void {
  const ids = marked(), sheet = sheetOf(plan, ids[0]!);
  for (const id of ids) if (!plan.parts.some((p) => p.id === id)) plan.gone.push(id);
  plan.parts = plan.parts.filter((p) => !ids.includes(p.id));
  now = pickOfSheet(plan, sheet) ?? "cover"; also = [];
  changed(true);
  canvas.focus({ preventScroll: true });
}
function remove(id: string): void {
  const i = plan.parts.findIndex((p) => p.id === id), sheet = sheetOf(plan, id);
  if (i >= 0) plan.parts.splice(i, 1); else plan.gone.push(id);
  now = pickOfSheet(plan, sheet) ?? "cover";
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
const own_ = () => own;
function write(id: string): void {
  const mine = own_();
  const own = plan.parts.find((p) => p.id === id), item = own ? undefined : itemOf({ form, plan }, id);
  const c = cards.find((c) => c.edit?.view.spots.some((s) => s.id === id)), spot = c?.edit!.view.spots.find((s) => s.id === id), layer = world.querySelector<HTMLElement>(`[data-key="${c?.key}"] .layer`);
  if (!spot || !layer || (own && own.kind !== "text") || item?.picture !== undefined) return;
  if (now !== id) choose(id);
  const text = own?.kind === "text" ? own.text : plan.texts[id] ?? item!.text, [key] = used(text), only = key && text.trim() === `{{${key}}}`;
  const value = only ? (mine ? valuesOf(mine, [key])[key]!.trim() : plan.samples[key] || exampleOf(key)) : text, look = (own ?? lift(form, plan, id)) as Extract<Part, { kind: "text" }>;
  const area = h("textarea", { className: "inline", value, "aria-label": only ? labelOf(key) : "テキスト" });
  const note = h("p", { className: "inline-note" }, only ? (mine === undefined ? `サンプル値: ${labelOf(key)}。文書ごとに変わります` : `${labelOf(key)}。原稿の文書情報に書き込みます`) : "テキスト。外側をクリックすると確定します");
  const left = own?.kind === "text" && own.label ? own.label.width : 0;
  Object.assign(area.style, { left: `${spot.box.x + left}px`, top: `${spot.box.y}px`, width: `${Math.max(120, spot.box.width - left)}px`, height: `${Math.max(28, spot.box.height)}px`, fontSize: `${(look.font.size ?? 11) * 4 / 3}px`, fontFamily: `"${look.font.name ?? plan.look.font}", "Hiragino Sans", "Noto Sans CJK JP", sans-serif`, fontWeight: look.font.bold ? "700" : "", textAlign: look.h === "general" ? "left" : look.h });
  Object.assign(note.style, { left: `${spot.box.x + left}px`, top: `${spot.box.y}px` });
  const fresh = world.querySelector<HTMLElement>(`[data-key="${c!.key}"] .layer`)!;
  const done = () => {
    if (!inline) return;
    inline = undefined; area.remove(); note.remove();
    if (area.value === value) return drawCanvas();
    if (only && mine !== undefined) inform(key, area.value.trim());
    else if (only) plan.samples[key] = area.value.trim();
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

/** variables の外に書いた変数を、中に移す */
function tidyFront(keys: string[]): void {
  own = gather(text(), keys);
  pen.set(own);
  changed(true);
}
/** 原稿の文書情報を書き換える */
function inform(key: string, value: string): void {
  own = key === "title" ? setTitle(text(), value) : setFront(text(), key, value);
  pen.set(own);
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
  ["paint", "ペイント", "マス目を1つずつ塗る", "paint", "B"],
];
/** ツールを持つ。指で使うときと画像は、空いた所にすぐ置く */
function hold(kind: Adding | undefined): void {
  inline?.done();
  kitOpen = false;
  if (aside === "template") { aside = undefined; draw(); }
  if (kind && !cards.some((c) => c.edit)) { say("表紙か、ヘッダーフッターの枠を追加すると、パーツを配置できます"); kind = undefined; }
  tool = undefined;
  if (kind === "image" || (kind && (narrow.matches || matchMedia("(pointer: coarse)").matches))) place(kind);
  else tool = kind;
  drawTools(); drawBanner();
}
type Blank<T> = T extends Part ? Omit<T, "id" | "sheet" | keyof Box> : never;
/** パーツを置く。場所を決めていなければ、空いた所を探す */
function place(kind: Adding, where?: { card: Card; box: Box; drawn: boolean }): void {
  const sheet = sheetNow();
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
// マス目ペイント。なぞったセルを塗る
canvas.addEventListener("pointerdown", (e) => {
  if (tool !== "paint" || e.button || desk.hand || (e.target as Element).closest(".over")) return;
  const q = desk.at(e), card = cards.find(({ box: b, edit }) => edit && q.x >= b.x && q.x <= b.x + b.width && q.y >= b.y && q.y <= b.y + edit.high);
  e.preventDefault(); e.stopPropagation();
  if (!card) return;
  const { view, index, high } = card.edit!, s = view.sheet, xs = starts(s.colPx), ys = starts(s.rowPx);
  const here = isPart(now) ? plan.parts.find((p): p is TextPart => p.id === now && p.kind === "text" && Boolean(p.paint) && p.sheet === index) : undefined;
  const p: TextPart = here ?? { kind: "text", id: partId(), sheet: index, x: 0, y: 0, width: 0, height: 0, text: "", font: {}, h: "left", v: "center", fill: null, border: {}, paint: [] };
  const at = (m: PointerEvent) => { const a = desk.at(m); return { x: a.x - card.box.x, y: a.y - card.box.y }; };
  const stroke = (x: number, y: number) => {
    const c = xs.findLastIndex((v) => v <= x), r = ys.findLastIndex((v) => v <= y), from = Math.floor((brush.size - 1) / 2), list = [];
    for (let i = 0; i < brush.size; i++) for (let j = 0; j < brush.size; j++) { const [cc, rr] = [c - from + i, r - from + j]; if (cc >= 0 && rr >= 0 && cc < s.colPx.length && rr < s.rowPx.length && ys[rr + 1]! <= high) list.push({ x: xs[cc]!, y: ys[rr]!, w: s.colPx[cc]!, h: s.rowPx[rr]! }); }
    if (list.length) dab(p, list);
  };
  let last = at(e);
  const go = (to: { x: number; y: number }) => { const n = Math.max(1, Math.ceil(Math.hypot(to.x - last.x, to.y - last.y) / 8)); for (let i = 1; i <= n; i++) stroke(last.x + ((to.x - last.x) * i) / n, last.y + ((to.y - last.y) * i) / n); last = to; if (p.paint!.length) view.redraw(p); };
  go(last);
  const move = (m: PointerEvent) => go(at(m));
  const end = () => {
    removeEventListener("pointermove", move); removeEventListener("pointerup", end); removeEventListener("pointercancel", end);
    const eat = (c: Event) => { c.stopPropagation(); c.preventDefault(); };
    addEventListener("click", eat, { capture: true, once: true });
    setTimeout(() => { removeEventListener("click", eat, { capture: true }); if (!p.paint!.length) return; if (!here) { plan.parts.push(p); record(true); later(); } else changed(true); choose(p.id); tool = "paint"; drawTools(); drawBanner(); drawSide(); });
  };
  addEventListener("pointermove", move); addEventListener("pointerup", end); addEventListener("pointercancel", end);
}, true);
// Shift を押しながらのドラッグで、囲んだパーツを選ぶ
canvas.addEventListener("pointerdown", (e) => {
  if (tool || !e.shiftKey || e.button || narrow.matches || desk.hand || rawNow() || (e.target as Element).closest(".over, .spot, textarea")) return;
  const from = desk.at(e), band = h("div", { className: "band" });
  let box: Box | undefined;
  const move = (m: PointerEvent) => {
    if (!box && Math.hypot(m.clientX - e.clientX, m.clientY - e.clientY) < 5) return;
    const to = desk.at(m);
    box = { x: Math.min(from.x, to.x), y: Math.min(from.y, to.y), width: Math.abs(to.x - from.x), height: Math.abs(to.y - from.y) };
    Object.assign(band.style, { left: `${box.x}px`, top: `${box.y}px`, width: `${box.width}px`, height: `${box.height}px` });
    if (!band.isConnected) world.append(band);
  };
  const end = (m: PointerEvent) => {
    removeEventListener("pointermove", move); removeEventListener("pointerup", end); removeEventListener("pointercancel", end);
    band.remove();
    if (!box || m.type !== "pointerup") return;
    const eat = (c: Event) => { c.stopPropagation(); c.preventDefault(); };
    addEventListener("click", eat, { capture: true, once: true });
    setTimeout(() => removeEventListener("click", eat, { capture: true }));
    const sheet = sheetNow(), hits = cards.filter((c) => c.edit && (c.key === "cover" || c.key.startsWith("frame:")))
      .map((c) => ({ c, ids: within_(c.edit!, { ...box!, x: box!.x - c.box.x, y: box!.y - c.box.y }) })).filter((x) => x.ids.length);
    const best = hits.find((x) => x.c.edit!.index === sheet) ?? hits[0]; // 2枚にまたがったら、いま直しているほう
    if (best) choose(best.ids[0], false, best.ids.slice(1));
  };
  addEventListener("pointermove", move); addEventListener("pointerup", end); addEventListener("pointercancel", end);
}, true);
// ツールを持っている間は、押した所かドラッグした範囲に置く
canvas.addEventListener("pointerdown", (e) => {
  if (!tool || tool === "paint" || e.button || desk.hand || (e.target as Element).closest(".over")) return;
  e.preventDefault(); e.stopPropagation();
  const kind = tool, p = desk.at(e), card = cards.find(({ box: b, edit }) => edit && p.x >= b.x && p.x <= b.x + b.width && p.y >= b.y && p.y <= b.y + edit.high);
  if (!card) { say("パーツは、表紙か、ヘッダーフッターの枠に配置できます"); return; }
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
  if (rawNow() || t.closest("button, textarea, .over, .lid")) return;
  const key = t.closest<HTMLElement>(".card")?.dataset.key;
  const c = cards.find((c) => c.key === key);
  if (c?.from) nth = c.from.at;
  choose(narrow.matches ? undefined : c?.pick);
});

// ---- 右の欄が使う、画面の様子と操作

const api: Desk = {
  get form() { return form; }, get plan() { return plan; }, get result() { return result; }, get now() { return now; }, get comparing() { return comparing; }, get aside() { return aside; }, get post() { return post; },
  get manual() { return manual; }, get own() { return own; }, get doc() { return doc; }, get name() { return nameNow(); }, get base() { return baseNow(); }, get asset() { return asset; }, get images() { return images; }, get text() { return text(); }, get former() { return before && (before.own ?? ""); },
  changed, remove, finished, toInfo, copy: copyMarked, group, stack, removeAll, take: take_,
  get chosen() { return marked().map((id) => plan.parts.find((p) => p.id === id) ?? lift(form, plan, id)).filter((p) => p !== undefined); },
  spread(axis) { const ps = take_(), g = api.ground(ps[0]!.sheet); spread(ps, axis, snapper(g.sheet)); changed(true); },
  get painting() { return tool === "paint"; }, paint() { tool = tool === "paint" ? undefined : "paint"; drawTools(); drawBanner(); drawSide(); },
  get place() { return nth; },
  choosePlace: pickPlace,
  edit(md, said, to) {
    own = md; pen.set(md);
    nth = to?.at ?? 0; aside = undefined;
    const n = sectionOf(now);
    if (to) now = pickOf(to.name); else if (n !== undefined && !isReserved(n) && !places(md).some((p) => p.name === n)) now = undefined;
    if (narrow.matches && !to) sheetOpen = undefined;
    changed(true);
    if (said) say(said, "file", 8000, ["元に戻す", () => back(undo, redo)]);
    if (to?.line !== undefined && hasPen()) { const { line } = to; requestAnimationFrame(() => pen.go(line)); }
    if (to) whenBuilt(() => { if (now === pickOf(to.name)) reveal(now); });
  },
  toText(what, name) { const id = name === undefined ? what : `look:${what}:${name}`, all = zones().filter((x) => x.id === id); toText((all.find(({ key }) => key === anchor) ?? all.find(({ c }) => c.from?.at === nth) ?? all[0])?.z.line, what !== undefined); },
  another: () => void another(),
  reset() { own = undefined; pen.set(result?.kit.sample ?? ""); changed(true); },
  looks,
  wear(s, next) { wear(next); say(`テーマを「${s.name}」に変更しました`, "file", 8000, ["元に戻す", () => back(undo, redo)]); },
  shows: (what, name) => zones().some((x) => x.id === (name === undefined ? what : `look:${what}:${name}`)),
  choose: (id) => choose(id, !isPart(id)),
  showRaw(i) { const c = cards.find((c) => c.key === `raw:${i}`); if (c) desk.show(whole(c), "fit"); },
  close() { aside = undefined; if (narrow.matches) sheetOpen = undefined; draw(); },
  /** 使うシートや枠の行数が変わったので、変数の見当を付け直す */
  again() {
    const { samples } = plan, kept = Object.entries(plan.texts).filter(([id]) => isBandSheet(plan, Number(id.split("/")[0]))); // セクションだけの枠は、そのまま
    plan.texts = {}; plan.samples = {};
    guessTexts(form, plan);
    Object.assign(plan.texts, Object.fromEntries(kept));
    for (const [id, v] of Object.entries(manual)) { if (v === null) delete plan.texts[id]; else plan.texts[id] = v; }
    plan.samples = { ...plan.samples, ...samples };
    changed(true);
  },
  band(name, mode) { form = setMode(form, plan, name, mode); now = `bars:${name}`; changed(true); requestAnimationFrame(() => reveal(now)); },
  bandFrame(name, on) { form = setFrame(form, plan, name, on); changed(true); requestAnimationFrame(() => reveal(now)); },
  turn(to) { form = turn(form, plan, to); changed(true); requestAnimationFrame(first); },
  pageOn,
  copyLook(what) {
    if (!pick) compared = comparing;
    pick = what; comparing = true;
    if (narrow.matches) sheetOpen = undefined;
    draw();
    const c = cards.find((c) => c.key === `old:${plan.body}`) ?? cards.find((c) => c.key.startsWith("old:") && c.key !== `old:${plan.cover}`) ?? cards.find((c) => c.key.startsWith("old:"));
    if (c) requestAnimationFrame(() => desk.show({ ...whole(c), height: Math.min(c.leaf.height, c.leaf.width) }, "fit"));
  },
  pickImage: chooseImage,
  changedView: () => drawSide(),
  addPictures: () => pickPictures((f) => void addImages(f, "list")),
  insertPicture: insertImage, dropPictures: dropImages,
  swapPicture: (name) => pickPictures(([f]) => void swapImage(name, f!), false),
  toLine(line) { if (narrow.matches) { aside = sheetOpen = undefined; draw(); } toText(line); },
  ground(sheet) {
    const e = cards.find((c) => c.edit?.index === sheet)?.edit;
    if (e) return { sheet: e.view.sheet, width: e.view.width, height: e.high };
    const s = form.sheets[sheet]!;
    return { sheet: s, width: sum(s.colPx), height: pickOfSheet(plan, sheet) ? starts(s.rowPx)[rowsIn(form, plan, sheet)]! : sum(s.rowPx) };
  },
};
/** 同じ名前のセクションのうち、1つを選ぶ */
function pickPlace(name: string, at: number): void {
  nth = at;
  choose(`section:${name}`);
  const p = places(text()).filter((p) => p.name === name)[at];
  if (p && hasPen() && !narrow.matches) pen.go(p.from);
  requestAnimationFrame(() => reveal(now));
}
/** 次に変換し終わってから行う */
function whenBuilt(go: () => void): void { const mine = count; const wait = () => { if (count === mine) setTimeout(wait, 60); else setTimeout(go, 160); }; wait(); }
/** スイッチを切って原稿から消したセクション。また入れたときに、同じ中身で戻す */
const taken: { [page: string]: { before: string; after: string; block: string[] } } = {};
function takeOut(page: "history" | "toc", p: Place): void {
  const before = own!;
  own = dropSection(before, p);
  taken[page] = { before, after: own, block: before.split("\n").slice(p.from, p.to + 1) };
}
function pageOn(page: "cover" | "frame" | "history" | "toc", on: boolean): void {
  if (own !== undefined && page === "history") { // 変更履歴は原稿の中の表なので、原稿にも足し引きする
    const p = places(own).find((p) => p.name === "revisions");
    plan.look.history.use = on;
    if (!on && p) { takeOut("history", p); say("変更履歴を原稿から外しました。オンにすると、同じ内容で戻ります", "file", 8000, ["元に戻す", () => back(undo, redo)]); }
    if (on) say("");
    const kept = on && !p ? taken.history : undefined;
    if (kept?.after === own) own = kept.before;
    else if (on && !p) own = setRevisions(own, columns() ?? [], [{ version: front(own)?.fields.version || "1.0", date: today(), description: "新規作成", author: front(own)?.fields.author ?? "" }]);
    const q = kept && own !== kept.before ? places(own).find((p) => p.name === "revisions") : undefined; // そのあと原稿を直していれば、中身だけ戻す
    if (kept && q) { const lines = own.split("\n"); lines.splice(q.from, q.to - q.from + 1, ...kept.block); own = lines.join("\n"); }
    pen.set(own);
  }
  if (own !== undefined && page === "toc" && on && taken.toc?.after === own) { own = taken.toc.before; pen.set(own); }
  if (own !== undefined && page === "toc" && !on) { // 原稿に書き出してあれば、それも消す
    const p = places(own).find((p) => p.name === "toc");
    if (p) { takeOut("toc", p); pen.set(own); say("目次を原稿から外しました。オンにすると、同じ場所に戻ります", "file", 8000, ["元に戻す", () => back(undo, redo)]); }
  }
  if (page === "history" || page === "toc") plan.look[page].use = on;
  if (page === "cover") plan.cover = on ? 0 : -1;
  if (page === "frame") {
    plan.body = on ? 1 : -1;
    if (on && !plan.parts.some((p) => p.sheet === 1)) { const f = frameParts(plan.look, 1, form.sheets[1]!.colPx.length); plan.frame = f.frame; plan.parts.push(...f.parts); }
    if (plan.bars) { // 枠と同じ文字が2か所に出ないようにする。自分で決めた文字は、そのまま残す
      const usual = { left: "{{title}} {{subtitle}}", center: "", right: "{{document_id}}" }, { header } = plan.bars, same = (b: typeof usual) => (["left", "center", "right"] as const).every((k) => b[k].trim() === header[k].trim());
      if (on && same(usual)) plan.bars.header = { left: "", center: "", right: "" };
      if (!on && same({ left: "", center: "", right: "" })) plan.bars.header = usual;
    }
    if (on && !plan.frame) plan.frame = 3;
  }
  now = page; aside = undefined;
  changed(true);
  if (on) { const mine = count; const wait = () => { if (count === mine) setTimeout(wait, 60); else setTimeout(() => { if (now === page) reveal(page); }, 120); }; wait(); }
}

// ---- まわりの欄

function draw(): void {
  const work = $("work");
  work.dataset.sheet = narrow.matches ? sheetOpen ?? "" : "";
  const v = viewNow(), name = $("name") as HTMLInputElement;
  work.dataset.view = v;
  work.dataset.aside = aside ?? "";
  work.dataset.panel = narrow.matches || v === "canvas" || aside || (v === "split" && panelOn) ? "on" : "off";
  name.setAttribute("aria-label", doc ? "文書名" : "テーマ名"); name.title = doc ? "文書名" : "テーマ名";
  if (document.activeElement !== name) name.value = nameNow();
  if (spotBack && aside !== "template") { desk.go(spotBack); spotBack = undefined; }
  drawViews(); drawCanvas(); drawTree(); drawTools(); drawBanner(); drawTrouble(); drawActions(); drawSide(); syncYaml(); drawEdges();
}
let viewed = "";
// テーマの YAML。左の一覧で選ぶと、右のペインに出す
const yamlNow = () => aside === "yaml" && (!narrow.matches || sheetOpen === "side");
const yaml = yamlPane($("yaml"), { apply: readYamlText, close: () => { api.close(); $("tree").querySelector<HTMLElement>("[data-go=yaml]")?.focus({ preventScroll: true }); } });
function openYaml(): void {
  if (yamlNow()) return yaml.focus();
  aside = "yaml"; asset = undefined;
  if (narrow.matches) sheetOpen = "side";
  if (!hasPen() && pick) endPick();
  draw();
  requestAnimationFrame(() => { tuck(); if (now) requestAnimationFrame(() => reveal(now)); });
}
/** 選んでいるものの設定が、YAML のどこにあるか */
function yamlPath(): string[] | undefined {
  const at = now ?? "", name = sectionOf(at), look = /^look:(\w+):/.exec(at)?.[1];
  const key = (k: string) => (/^h[1-3]$/.test(k) ? ["headings", k] : k === "body" ? ["text"] : k === "table" ? ["table"] : undefined);
  if (look) return ["sections", name!, ...(key(look) ?? [])];
  if (name !== undefined) return ["sections", name];
  if (at.startsWith("bars:")) return at === "bars:cover" ? ["cover"] : ["sections", at.slice(5), "frame"];
  return at === "frame" ? ["header"] : at === "cover" ? ["sheets", "cover"] : at === "toc" ? ["sections", "toc"] : at === "history" ? ["revisions"] : key(at);
}
function syncYaml(): void {
  if (!yamlNow() || !result) return;
  const text = result.kit.theme, path = yamlPath();
  yaml.sync(text, path && yamlLine(text, path));
}
/** YAML の文字を、画面の決めごとに移す */
async function readYamlText(words: string): Promise<Problem[]> {
  for (;;) {
    const at = edits, mine = kept, r = await applyYaml(form, plan, words, text());
    if (kept !== mine) return [];
    if (at !== edits) continue; // 読む間に、画面で直した
    if ("problems" in r) return r.problems;
    const { history, toc } = plan.look, was = now, want = { history: r.plan.look.history.use, toc: r.plan.look.toc.use };
    ({ form, plan } = r);
    for (const page of ["history", "toc"] as const) if (own !== undefined && want[page] !== (page === "toc" ? toc : history).use) { plan.look[page].use = !want[page]; pageOn(page, want[page]); } // 原稿のセクションも足し引きする
    now = was; settle();
    record(false); draw(); later();
    return [];
  }
}
function drawViews(): void {
  const key = `${narrow.matches}/${viewNow()}`;
  if (key === viewed) return;
  viewed = key;
  const list = [["原稿", "write"], ["分割", "split"], ["キャンバス", "canvas"]] as const, held = $("views").contains(document.activeElement);
  $("views").replaceChildren(seg("表示", narrow.matches ? list.filter(([, v]) => v !== "split") : list, viewNow(), setView));
  if (held) $("views").querySelector<HTMLElement>("[aria-pressed=true]")?.focus();
}
$("layers-open").addEventListener("click", () => { const box = $("layers-open").parentElement!, on = box.classList.toggle("is-open"); $("layers-open").setAttribute("aria-expanded", String(on)); });
// 原稿とキャンバスの境目
const divider = $("divider");
function split(percent: number | undefined, remember = true): void {
  const n = percent === undefined ? undefined : Math.round(Math.max(20, Math.min(80, percent)) * 10) / 10;
  if (n === undefined) $("work").style.removeProperty("--split"); else $("work").style.setProperty("--split", `${n}%`);
  divider.setAttribute("aria-valuenow", String(Math.round(n ?? 42)));
  if (remember) wish("split", String(n ?? ""));
}
divider.setAttribute("aria-valuemin", "20"); divider.setAttribute("aria-valuemax", "80");
split(Number(wish("split")) || undefined, false);
const partNow = () => ($("writer").getBoundingClientRect().width / $("work").clientWidth) * 100;
divider.addEventListener("pointerdown", (e) => {
  if (e.button) return;
  e.preventDefault();
  divider.setPointerCapture(e.pointerId); divider.classList.add("is-held");
  const off = e.clientX - divider.getBoundingClientRect().left;
  const move = (m: PointerEvent) => split(((m.clientX - off) / $("work").clientWidth) * 100, false);
  const end = () => { divider.classList.remove("is-held"); divider.removeEventListener("pointermove", move); for (const n of ["pointerup", "pointercancel"]) divider.removeEventListener(n, end); split(partNow()); };
  divider.addEventListener("pointermove", move);
  for (const n of ["pointerup", "pointercancel"]) divider.addEventListener(n, end);
});
divider.addEventListener("dblclick", () => split(undefined));
divider.addEventListener("keydown", (e) => {
  const by = ({ ArrowLeft: -3, ArrowRight: 3 } as Record<string, number>)[e.key];
  if (by) split(partNow() + by); else if (e.key === "Enter") split(undefined); else return;
  e.preventDefault(); e.stopPropagation();
});
// 左右のペインの幅。右は、YAML を出している間だけ別に覚える
const edges = (["left", "right"] as const).map((side) => {
  const el = $(`edge-${side}`), name = () => (side === "left" ? "list" : aside === "yaml" ? "yaml" : "side"), size = () => document.querySelector<HTMLElement>(`#work > .${side}`)!.getBoundingClientRect().width;
  const put = (key: string, n: number | undefined) => { if (n) $("work").style.setProperty(`--w-${key}`, `${Math.round(n)}px`); else $("work").style.removeProperty(`--w-${key}`); };
  const told = () => el.setAttribute("aria-valuenow", String(Math.round(size())));
  const keep = (n: number | undefined) => { put(name(), n); if (n) put(name(), n = size()); wish(`width-${name()}`, n ? String(Math.round(n)) : ""); told(); }; // 広げられるところまでの幅を覚える
  for (const key of side === "left" ? ["list"] : ["side", "yaml"]) put(key, Number(wish(`width-${key}`)) || undefined);
  el.setAttribute("aria-valuemin", side === "left" ? "180" : "240"); el.setAttribute("aria-valuemax", "1200");
  el.addEventListener("pointerdown", (e) => {
    if (e.button) return;
    e.preventDefault(); el.focus({ preventScroll: true });
    el.setPointerCapture(e.pointerId); el.classList.add("is-held");
    const from = size(), x = e.clientX, key = name();
    let to: number | undefined;
    const move = (m: PointerEvent) => put(key, to = Math.max(1, from + (m.clientX - x) * (side === "left" ? 1 : -1)));
    const end = () => { el.classList.remove("is-held"); el.removeEventListener("pointermove", move); for (const n of ["pointerup", "pointercancel"]) el.removeEventListener(n, end); if (to) keep(to); };
    el.addEventListener("pointermove", move);
    for (const n of ["pointerup", "pointercancel"]) el.addEventListener(n, end);
  });
  el.addEventListener("dblclick", () => keep(undefined));
  el.addEventListener("keydown", (e) => {
    const by = ({ ArrowLeft: -16, ArrowRight: 16 } as Record<string, number>)[e.key];
    if (by) keep(size() + (side === "left" ? by : -by)); else if (e.key === "Enter") keep(undefined); else return;
    e.preventDefault(); e.stopPropagation();
  });
  return told;
});
const drawEdges = (): void => edges.forEach((told) => told());
function drawSide(): void {
  if (aside === "yaml") { $("side").replaceChildren(); onSide = aside; return; }
  const side = $("side"), open = [...side.querySelectorAll("details[open]")].map((d) => (d as HTMLElement).dataset.name), at = aside ?? now ?? "", top = side.scrollTop;
  const held = (document.activeElement as HTMLElement | null)?.closest<HTMLElement>("#side [data-hold]")?.dataset.hold;
  side.replaceChildren(...panel(api));
  for (const d of side.querySelectorAll("details")) if (open.includes(d.dataset.name)) d.open = true;
  side.scrollTop = at === onSide ? top : 0;
  if (held) side.querySelector<HTMLElement>(`[data-hold="${CSS.escape(held)}"]`)?.focus({ preventScroll: true });
  onSide = at;
}
/** エクスポートかアセットの欄を、右に出す。出ていれば閉じる */
function show(what: Aside): void {
  aside = aside === what ? undefined : what; asset = undefined;
  if (narrow.matches) sheetOpen = aside && "side";
  draw();
  if (aside) $("side").querySelector<HTMLElement>(".title .icon")?.focus({ preventScroll: true });
}
/** アセットの欄を開いて、その画像を見せる */
function showAsset(name?: string): void {
  aside = "assets"; asset = name;
  if (narrow.matches) sheetOpen = "side"; else if (view === "split") panelOn = true;
  draw();
  if (name !== undefined) $("side").querySelector(`[data-asset="${CSS.escape(name)}"]`)?.scrollIntoView({ block: "center" });
}
function drawActions(): void {
  $("actions").replaceChildren(...[
    !narrow.matches && view === "split" && h("button", { type: "button", className: "button", "aria-pressed": String(panelOn && !aside), title: "色、フォント、パーツなどの欄を、右に表示します", onclick: () => { panelOn = Boolean(aside) || !panelOn; aside = undefined; wish("panel", panelOn ? "on" : "off"); draw(); } }, "プロパティ"),
    hasOriginal(plan) && hasCanvas() && h("button", { type: "button", className: "button", "aria-pressed": String(comparing), title: "元の様式を、出力の下に並べて比較します", onclick: () => { pick = undefined; comparing = !comparing; if (narrow.matches) sheetOpen = undefined; draw(); requestAnimationFrame(comparing ? fitAll : first); } }, "比較"),
    h("button", { type: "button", className: "button primary", "aria-pressed": String(aside === "export"), onclick: () => show("export") }, "エクスポート"),
  ].filter((x) => x !== false));
}
function drawTrouble(): void {
  const box = $("trouble"), lost = (result?.kit.lost ?? []).filter((id) => plan.parts.some((p) => p.id === id));
  const bad = result?.broken ?? [];
  const text = error ? `変換エラー: ${error}` : lost.length ? `Excel に入らないパーツが ${lost.length} 個あります` : bad.length ? `${bad[0]!.split(/[:\n]/)[0]}${bad.length > 1 ? `（ほか ${bad.length - 1} 個）` : ""}` : "";
  box.hidden = !text;
  if (box.dataset.text === text) return; // 同じことを、何度も読み上げない
  box.dataset.text = text;
  box.replaceChildren(h("p", {}, text), error ? (lineIn(error) === undefined ? "" : h("button", { type: "button", className: "button", onclick: () => toText(lineIn(error), true) }, "その行へ")) : h("button", { type: "button", className: "button", onclick: () => choose(lost[0], true) }, "表示"));
}
function drawBanner(): void {
  const box = $("banner"), name = TOOLS.find(([k]) => k === tool)?.[1];
  const text = rawNow() ? "template.xlsx の中身を表示しています（表示のみ）" : pick ? (pick === "table" ? "元の様式で、表の見出し行のセルを1つクリックしてください" : `元の様式から、見出し${pick[1]}の参照元にするテキストをクリックしてください`) : tool ? `${tool === "paint" ? "塗りたいマス目をなぞってください" : `${name}の配置先をクリックするか、ドラッグしてください`}` : "";
  box.hidden = !text;
  canvas.classList.toggle("is-placing", Boolean(tool));
  if (box.dataset.text === text) return;
  box.dataset.text = text;
  box.replaceChildren(h("p", {}, text), h("button", { type: "button", className: "button", onclick: () => (aside === "template" ? api.close() : stop()) }, aside === "template" ? "編集に戻る" : "キャンセル"));
}
/** 置くのと、参照元を選ぶのをやめる */
function stop(): void { const back = Boolean(pick); tool = undefined; endPick(); draw(); if (back) requestAnimationFrame(() => reveal(now)); }
/** 参照元を選び終えたら、比較する並べ方も、選ぶ前に戻す */
function endPick(): void { if (pick) comparing = compared; pick = undefined; }

// 左の一覧

/** 左の一覧で指している行のパーツを、キャンバスでも目立たせる */
function hint(id?: string): void { for (const e of world.querySelectorAll<HTMLElement>(".spot")) e.classList.toggle("is-hint", e.dataset.id === id); }
/** パーツの名前を、左の一覧の行の中で変える */
function callPart(id: string): void {
  const p = plan.parts.find((p) => p.id === id), go = $("tree").querySelector<HTMLElement>(`[data-go="${CSS.escape(id)}"]`);
  if (!p || !go) return;
  let over = false;
  const end = (save: boolean) => { if (over) return; over = true; const v = input.value.trim(); input.remove(); if (save && v !== (p.name ?? partName(p))) { if (v) p.name = v; else delete p.name; changed(true); } drawTree(); $("tree").querySelector<HTMLElement>(`[data-go="${CSS.escape(id)}"]`)?.focus(); };
  const input = h("input", { className: "call", value: partName(p), "aria-label": "パーツの名前", onkeydown: (e: KeyboardEvent) => { e.stopPropagation(); if (e.isComposing) return; if (e.key === "Enter") end(true); if (e.key === "Escape") end(false); }, onblur: () => end(true) });
  go.replaceWith(input); input.focus(); input.select();
}
/** ヘッダーフッターの行が入っている、折り畳みの名前 */
const foldOf = (id: string): string => (id === "frame" ? "default" : id === "bars:cover" ? "cover" : pickOf(id.slice(5)));
function drawTree(): void {
  if (document.activeElement?.classList.contains("call") && $("tree").contains(document.activeElement)) return; // 名前を変えている間は、作り直さない
  const tree = $("tree"), top = tree.scrollTop, open = new Set([...tree.querySelectorAll<HTMLElement>("details[open]")].map((d) => d.dataset.name)), held = (document.activeElement as HTMLElement | null)?.closest<HTMLElement>("#tree [data-go]")?.dataset.go;
  const lost = result?.kit.lost ?? [], ons = new Set<Picked>(marked().length > 1 ? marked() : [now]);
  const row = (id: Picked, name: string, ic: Icon, over: { note?: string; deep?: boolean; off?: boolean; on?: HTMLElement | false; now?: boolean; go?: () => void; name?: boolean } = {}) => h("li", { className: [over.deep && "is-deep", over.off && "is-off", (over.now ?? (!aside && ons.has(id))) && "is-now"].filter(Boolean).join(" ") },
    h("button", { type: "button", className: "go", "data-go": id ?? "all", "aria-current": (over.now ?? (!aside && ons.has(id))) ? "true" : undefined, onpointerenter: isPart(id) && (() => hint(id)), onpointerleave: isPart(id) && (() => hint()), onclick: over.go ?? ((e: MouseEvent) => (over.name && e.detail === 2 ? callPart(id!) : isPart(id) && (e.shiftKey || e.metaKey || e.ctrlKey) ? toggleMark(id) : choose(id, true))) }, icon(ic), h("span", {}, name), over.note && h("em", {}, over.note)), over.on);
  const inside = (sheet: number): HTMLElement[] => {
    const list = (id: string, box: Box, el: HTMLElement) => ({ id, box, el });
    const spots = new Map(cards.find((c) => c.edit?.index === sheet)?.edit?.view.spots.map((s) => [s.id, s.box]) ?? []);
    const g = api.ground(sheet).sheet, xs = starts(g.colPx), ys = starts(g.rowPx), cell = (v: number, line: number[]) => Math.max(0, line.findLastIndex((n) => n <= v + 1));
    /** 線のある所。キャンバスの列と行の番号で言う */
    const where = (p: TextPart, name: string) => {
      const x = letters(cell(!p.repeat && p.border.right && !p.border.left ? p.x + p.width - 2 : p.x, xs)), y = cell(!p.repeat && p.border.bottom && !p.border.top ? p.y + p.height - 2 : p.y, ys) + 1;
      return p.repeat ? `${x}${y} から` : name === "横の線" ? `${y} 行` : name === "縦の線" ? `${x} 列` : `${x}${y}`;
    };
    const own = plan.parts.filter((p) => p.sheet === sheet && !(p.kind === "text" && p.back)).map((p) => {
      const line = lineName(p), ic: Icon = line ? ({ 横の線: "line", 縦の線: "upright", 格子の線: "grid" } as Record<string, Icon>)[line] ?? "box" : p.kind === "image" ? "image" : p.kind === "stamps" ? "stamps" : !p.text.trim() ? "box" : used(p.text).length ? "key" : "text";
      const note = lost.includes(p.id) ? "範囲外" : line && !p.name ? where(p as TextPart, line) : p.group ? "グループ" : undefined;
      return { ...list(p.id, p, row(p.id, partName(p), ic, { deep: true, note, name: true })), line: Boolean(line) && !p.name };
    });
    const lines = own.filter((x) => x.line), folded = lines.length > 2 ? lines : [], shown = own.filter((x) => !folded.includes(x));
    const all = plan.base ? [] : items(form, plan, sheet), set = (i: Item) => plan.texts[i.id] !== undefined || used(i.text).length > 0;
    const it = (i: Item) => { const keys = used(plan.texts[i.id] ?? i.text).map(labelOf).join("・"); return list(i.id, spots.get(i.id) ?? { x: 0, y: 0, width: 0, height: 0 }, row(i.id, keys || (i.picture !== undefined ? "画像" : (plan.texts[i.id] ?? i.text).replace(/\s+/g, " ") || "空のセル"), i.picture !== undefined ? "image" : keys ? "key" : "text", { deep: true })); };
    const order = (l: ReturnType<typeof list>[]) => l.sort((a, b) => a.box.y - b.box.y || a.box.x - b.box.x).map((x) => x.el);
    const rest = all.filter((i) => !set(i) && (i.text || i.picture !== undefined));
    const fold = (key: string, name: string, l: ReturnType<typeof list>[]) => (l.length ? [h("li", { className: "is-deep" }, h("details", { "data-name": `${key}${sheet}`, open: l.some((i) => ons.has(i.id)) || undefined }, h("summary", {}, `${name} ${l.length}`), h("ul", {}, order(l))))] : []);
    return [...order([...shown, ...all.filter(set).map(it)]), ...fold("lines", "線", folded), ...(rest.length ? [h("li", { className: "is-deep" }, h("details", { "data-name": `rest${sheet}`, open: rest.some((i) => i.id === now) || undefined }, h("summary", {}, `固定のテキスト ${rest.length}`), h("ul", {}, order(rest.map(it)))))] : [])];
  };
  const { history, toc } = plan.look, base = Boolean(plan.base);
  const spots = places(text()), looks = looksOf(plan), names = [...new Set([...spots.map((p) => p.name), ...Object.keys(looks)])].filter((n) => !isReserved(n) || (n !== "toc" && n !== "revisions" && spots.some((p) => p.name === n)));
  // 中のものを選んだら、畳んであっても開く
  const within = sectionOf(now), part = isPart(now) ? sheetOf(plan, now) : undefined;
  if (treeAt !== now) { const key = now?.startsWith("look:") ? pickOf(within!) : isZone(now) ? "default" : part === undefined ? "" : part === plan.cover ? "cover" : `bar/${pickOfSheet(plan, part)}`;
    for (const k of key.startsWith("bar/") ? [foldOf(key.slice(4)), key] : now === "frame" || now?.startsWith("bars:") ? [foldOf(now)] : [key]) if (k) unfold(k, true); }
  const design = (name?: string) => (name === undefined ? (["h1", "h2", "h3", "body", "table"] as const) : designsOf(name)).map((what) => row(name === undefined ? what : `look:${what}:${name}`, DESIGNS[what], what === "table" ? "grid" : "text", { deep: true, note: name !== undefined && designOf(looks[name], what) ? "変更あり" : undefined }));
  /** 折り畳める行。key は、覚えておく名前 */
  const foldable = (key: string, name: string, ic: Icon, over: Parameters<typeof row>[3], kids: HTMLElement[], id: Picked = key, top = false) => {
    const is = unfolded.has(key), li = row(id, name, ic, over);
    li.classList.add("is-fold");
    const arrow = kids.length ? h("button", { type: "button", className: "fold", "data-go": `fold/${key}`, "aria-expanded": String(is), "aria-label": `${name}の中を${is ? "閉じる" : "開く"}`, onclick: () => { unfold(key, !is); drawTree(); } }, icon("fold")) : h("span", { className: "fold" });
    if (top) { li.classList.add("is-top"); if (kids.length) li.append(arrow); } else li.prepend(arrow); // テーマ全体や YAML と並ぶ行は、名前の位置をそろえ、矢印を右に置く
    return [li, ...(is ? kids : [])];
  };
  /** セクションのヘッダーフッター。自分の枠を持っていれば、中のパーツも出す */
  const band = (name?: string): HTMLElement[] => {
    const id = name === undefined ? "frame" : `bars:${name}`, mode = name === undefined ? undefined : modeOf(plan, name), f = name === undefined ? frameFor(plan, undefined) : mode === "own" ? frameFor(plan, name) : undefined;
    const list = foldable(`bar/${id}`, "ヘッダーフッター", "head", { note: mode && { default: "継承", own: "個別", none: "なし" }[mode], off: mode === "none" }, f ? inside(f.sheet).map((li) => { li.classList.add("is-deeper"); return li; }) : [], id);
    list[0]!.classList.add("is-sub");
    return list;
  };
  const sections = names.flatMap((n) => {
    const mine = spots.filter((p) => p.name === n), id = `section:${n}`;
    return foldable(id, labelFor(n, spots, looks[n]), "page", { note: mine.length > 1 ? `${mine.length} ページ` : mine.length ? undefined : "未使用", off: !mine.length }, [
      ...(mine.length > 1 ? mine.map((p, i) => h("li", { className: `is-deep${!aside && now === id && nth === i ? " is-here" : ""}` }, h("button", { type: "button", className: "go", "data-go": `${id}/${i}`, onclick: () => pickPlace(n, i) }, icon("page"), h("span", {}, p.head?.text || `${i + 1}ページ目`)))) : []),
      ...band(n), ...design(n)]);
  });
  const pics = assetRows({ text: text(), images, plan, form });
  const on = (page: "cover" | "frame" | "history" | "toc", name: string, is: boolean) => toggle(name, is, (v) => pageOn(page, v));
  const group = (title: HTMLElement | string, ...kids: (HTMLElement | HTMLElement[] | false)[]) => h("section", {}, h("h2", {}, title), h("ul", {}, ...kids));
  const keys = ["cover", "history", "toc", "default", ...names.map((n) => `section:${n}`)], some = keys.some((k) => unfolded.has(k));
  const all = h("button", { type: "button", className: "all", "data-go": "fold-all", onclick: () => { for (const k of keys) unfold(k, !some); drawTree(); } }, some ? "すべて閉じる" : "すべて開く");
  tree.replaceChildren(
    h("ul", {}, row(undefined, "テーマ全体", "whole", { note: "色、フォント" }), row("yaml", "YAML", "code", { note: "theme.yaml", now: aside === "yaml", go: openYaml }), row("template", "Excel テンプレート", "grid", { note: TEMPLATE, now: aside === "template", go: openRaw }), row("sample", "サンプル原稿", "list", { note: "sample.md", now: aside === "sample", go: () => show("sample") }),
      ...foldable("assets", "アセット", "image", { note: pics.length ? `${pics.length}` : "なし", now: aside === "assets" && asset === undefined, go: () => (aside === "assets" && asset !== undefined ? showAsset() : show("assets")) }, pics.map(({ name, note, el, part }) => {
        const is = part ? !aside && now === part : aside === "assets" && asset === name;
        return h("li", { className: `is-deep is-asset${is ? " is-now" : ""}` }, h("button", { type: "button", className: "go", title: name, "data-go": `asset/${part ?? name}`, onclick: () => (part ? choose(part, true) : showAsset(name)) }, h("i", {}, el ?? icon("image")), h("span", {}, name), note && h("em", {}, note)));
      }), undefined, true)),
    h("section", {}, h("div", { className: "bar" }, h("h2", {}, "セクション"), all), h("ul", {},
      ...foldable("cover", "表紙", "page", { off: plan.cover < 0, on: base && on("cover", "表紙", plan.cover >= 0) }, plan.cover >= 0 ? [...band("cover"), ...inside(plan.cover)] : []),
      ...foldable("history", "変更履歴", "list", { off: !history.use, on: on("history", "変更履歴", history.use) }, history.use ? [...band("revisions"), ...design("revisions")] : []),
      ...foldable("toc", "目次", "list", { off: !toc.use, on: on("toc", "目次", toc.use) }, toc.use ? [...band("toc"), ...design("toc")] : []),
      ...foldable("default", "デフォルト", "page", { note: "ほかの章" }, [...band(), ...design()]),
      ...sections,
      h("li", { className: `is-add${aside === "sections" ? " is-now" : ""}` }, h("button", { type: "button", className: "go", "data-go": "sections", "aria-pressed": String(aside === "sections"), onclick: () => show("sections") }, icon("add"), h("span", {}, "セクションを追加"))))),
    ...(!hasOriginal(plan) ? [] : [group("元の様式", ...form.sheets.flatMap((s, i) => (isBandSheet(plan, i) ? [] : [row(`sheet:${i}`, s.name, "page", { note: i === plan.cover ? "表紙" : i === plan.body ? "ヘッダーフッター" : undefined })])))]),
  );
  for (const d of tree.querySelectorAll("details")) if (open.has(d.dataset.name)) d.open = true;
  tree.scrollTop = top;
  if (held) tree.querySelector<HTMLElement>(`[data-go="${CSS.escape(held)}"]`)?.focus({ preventScroll: true });
  const at = tree.querySelector<HTMLElement>(".is-now");
  if (at && treeAt !== now) { const [a, b] = [at.getBoundingClientRect(), tree.getBoundingClientRect()]; if (a.top < b.top || a.bottom > b.bottom) tree.scrollTop += a.top - b.top - b.height / 3; }
  treeAt = now;
}
let treeAt: Picked;
/** 左の一覧で開いている所。次に開いたときも、同じ形にする */
const unfolded = new Set((wish("tree") ?? "default").split("\n"));
function unfold(key: string, on: boolean): void { if (on) unfolded.add(key); else unfolded.delete(key); wish("tree", [...unfolded].join("\n")); }

// 下のツール

let kitOpen = false;
function drawTools(): void {
  const box = $("tools"), held = (document.activeElement as HTMLElement | null)?.closest<HTMLElement>("#tools [data-tool]")?.dataset.tool;
  const b = (id: string, name: string, ic: Icon, go: () => void, over: Record<string, unknown> = {}, tip = name) => h("button", { type: "button", "data-tool": id, title: tip, "aria-label": tip, onclick: go, ...over }, icon(ic), h("span", { "aria-hidden": "true" }, name));
  const sheet = (which: "list" | "side") => () => { kitOpen = false; sheetOpen = sheetOpen === which && !(which === "side" && aside) ? undefined : which; aside = undefined; draw(); };
  box.replaceChildren(
    h("div", { className: "phone" }, b("list", "レイヤー", "list", sheet("list"), { "aria-pressed": String(sheetOpen === "list") })),
    h("div", { className: "phone" }, b("add", "追加", "add", () => { kitOpen = !kitOpen; drawTools(); }, { "aria-expanded": String(kitOpen) }, "パーツを追加")),
    h("div", { className: kitOpen ? "kit is-open" : "kit" }, b("select", "選択", "select", () => hold(undefined), { "aria-pressed": String(!tool), className: "wide" }, "選択（V）"),
      TOOLS.map(([kind, name, note, ic, key]) => b(kind, name, ic, () => hold(tool === kind ? undefined : kind), { "aria-pressed": String(tool === kind) }, `${name}を追加: ${note}（${key}）`))),
    h("div", {}, b("undo", "戻す", "undo", () => back(undo, redo), { disabled: !undo.length }, "元に戻す"), b("redo", "やり直す", "redo", () => back(redo, undo), { disabled: !redo.length })),
    h("div", { className: "zooms" }, h("button", { type: "button", className: "wide", "aria-label": "縮小", title: "縮小", onclick: () => desk.zoom(desk.cam.k / 1.25) }, "−"), h("button", { type: "button", id: "percent", className: "wide", title: "100% で表示", onclick: () => desk.zoom(1) }), h("button", { type: "button", className: "wide", "aria-label": "拡大", title: "拡大", onclick: () => desk.zoom(desk.cam.k * 1.25) }, "+"), b("fit", "全体", "fit", () => { if (sheetOpen) { sheetOpen = undefined; draw(); } requestAnimationFrame(fitAll); }, {}, "全ページを表示（Shift + 1）")),
    h("div", { className: "phone" }, b("side", "プロパティ", "tune", sheet("side"), { "aria-pressed": String(sheetOpen === "side" && !aside) })),
  );
  if (held) box.querySelector<HTMLElement>(`[data-tool="${held}"]`)?.focus();
  pen.can(undo.length > 0, redo.length > 0);
  pen.assets(Object.keys(images).length, aside === "assets");
  drawZoom();
}
function drawZoom(): void { const p = document.getElementById("percent"); if (p) { const t = `${Math.round(desk.cam.k * 100)}%`; if (p.textContent !== t) { p.textContent = t; p.setAttribute("aria-label", `いまは ${t}。100% で表示`); } } }

// 左上のメニュー

function menu(open: boolean): void {
  const box = $("menu"), button = $("menu-open");
  if (open) {
    const item = (name: string, go: () => void, note?: string) => h("button", { type: "button", onclick: () => { menu(false); go(); } }, name, note && h("small", {}, note));
    box.replaceChildren(...[
      h("p", {}, source),
      item("ホームに戻る", () => go(false), "ドラフトは残ります"), h("hr"),
      item(doc ? "同じテーマで新しい仕様書" : "このテーマで仕様書を書く", () => void another(), "いまのドラフトは残ります"),
      before && item("前の原稿に戻す", swapBack, ".md を開く前の原稿です"), h("hr"),
      item("ドラフトをファイルに保存", () => void saveDraft()), item("ファイルを開く", () => anyPicker.click()), h("hr"),
      ...[...document.querySelectorAll<HTMLAnchorElement>(".top-nav a:not([aria-current]), .top-git")].map((a) => h("a", { href: a.href, target: "_blank", rel: "noopener" }, a.textContent)), h("hr"),
      item($("mode").title || "画面の明るさ", () => $("mode").click()),
    ].filter((x) => x !== undefined));
  }
  if (box.hidden === !open) return;
  box.hidden = !open; button.setAttribute("aria-expanded", String(open));
  if (open) box.querySelector<HTMLElement>("button")?.focus(); else if (box.contains(document.activeElement)) button.focus();
}
$("menu-open").append(...[...document.querySelectorAll(".logo > span")].map((s) => s.cloneNode(true)), icon("menu"));
$("menu-open").addEventListener("click", () => menu(Boolean($("menu").hidden)));
addEventListener("pointerdown", (e) => { if (!(e.target as Element).closest("#menu, #menu-open")) menu(false); if (kitOpen && !(e.target as Element).closest("#tools")) { kitOpen = false; drawTools(); } }, true);
const named = $("name") as HTMLInputElement;
named.addEventListener("input", () => { const v = named.value.trim(); if (!v) return; if (doc) inform("title", v); else plan.name = v; record(false); later(); });
named.addEventListener("change", () => { named.value = nameNow(); if (aside) drawSide(); });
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
    if (aside) return api.close();
    if (now?.startsWith("look:")) return choose(pickOf(sectionOf(now)!));
    return choose(isZone(now) ? "default" : isPart(now) ? (sheetOf(plan, now) === plan.cover ? "cover" : "frame") : undefined);
  }
  if (t.id === "md" && mod && (key === "z" || key === "y")) { e.preventDefault(); return key === "y" || e.shiftKey ? back(redo, undo) : back(undo, redo); }
  if (typing(e)) return;
  if (mod && key === "z") { e.preventDefault(); return e.shiftKey ? back(redo, undo) : back(undo, redo); }
  if (mod && key === "y") { e.preventDefault(); return back(redo, undo); }
  if (mod && key === "d" && isPart(now)) { e.preventDefault(); return copyMarked(); }
  if (e.key === "F2" && isPart(now) && !narrow.matches) { e.preventDefault(); callPart(now); return; }
  if (mod && key === "g" && isPart(now)) { e.preventDefault(); if (e.shiftKey || marked().length > 1) group(!e.shiftKey); return; }
  if (mod && key === "a" && (t === document.body || t.closest("#canvas"))) {
    const sheet = sheetNow(), edit = cards.find((c) => c.edit?.index === sheet)?.edit, ids = edit ? within_(edit) : [];
    if (ids.length) { e.preventDefault(); choose(ids[0], false, ids.slice(1)); }
    return;
  }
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
  if (key === "Delete" || key === "Backspace") { e.preventDefault(); return removeAll(); }
  const way = ({ ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] } as const)[key as "ArrowLeft"];
  const at = way && cards.find((c) => c.edit?.view.spots.some((s) => s.id === now))?.edit, spot = at?.view.spots.find((s) => s.id === now);
  if (!way || !at || !spot) return;
  e.preventDefault();
  const on = marked();
  if (on.length > 1) {
    const step = gridStep(at.view.sheet), n = e.shiftKey ? 5 : 1, ps = take_(), { dx, dy } = shifted(ps, way[0] * step.x * n, way[1] * step.y * n, at.view.width, at.high);
    for (const p of ps) { p.x += dx; p.y += dy; }
  } else Object.assign(partOf(now), nudged(at.view, spot, way, e.altKey, e.shiftKey ? 5 : 1, at.high));
  record(false); later(); draw(); reveal(now);
});
const letGo = () => { desk.hand = false; canvas.classList.remove("is-hand"); };
addEventListener("keyup", (e) => { if (e.key !== " ") return; if (desk.hand) e.preventDefault(); letGo(); });
addEventListener("blur", letGo);

// ---- 始める

const picker = $("picker") as HTMLInputElement;
$("open").addEventListener("click", () => picker.click());
picker.addEventListener("change", () => { const f = picker.files?.[0]; picker.value = ""; if (f) void (/\.xls[xm]$/i.test(f.name) ? bytes(f).then((d) => open(f.name.replace(/\.xls[xm]$/i, ""), d)) : openFiles([f])); });
$("example").addEventListener("click", () => void open("画面設計書", SAMPLE));
const anyPicker = $("any-picker") as HTMLInputElement; // 入口と編集中のメニューで同じもの。ドラフトも、エクスポートしたテーマも、様式も選べる
$("file-open").addEventListener("click", () => anyPicker.click());
anyPicker.addEventListener("change", () => { const files = [...anyPicker.files ?? []]; anyPicker.value = ""; void openFiles(files, "file-refused"); });
document.addEventListener("visibilitychange", () => { if (document.hidden) void flush(); else if (!$("home").hidden) void drawKept(); });
addEventListener("pagehide", () => void flush());
// 書き終わっていない間と、保存できていないときだけ、閉じる前に確かめる
addEventListener("beforeunload", (e) => { const left = dirty || jobs > 0; void flush(); if (left) e.preventDefault(); });
$("md-open").addEventListener("click", () => mdPicker.click());
/** ドロップしたら何が起きるかを、重ねて見せる */
function drawDropping(): void {
  const rows: [string, string][] = $("work").hidden ? [[".md", "仕様書として開く"], [".xlsx", "様式をインポート"], [".zip", "ドラフトかテーマを開く"]]
    : doc ? [[".md", "原稿を置き換える"], ["画像", "アセットに追加"], [".xlsx", "様式をテーマとして使う"], [".zip", "テーマなら使う、ドラフトなら開く"]]
      : [[".md", "プレビューの原稿に使う"], ["画像", "アセットに追加"], [".xlsx", "様式をインポート"], [".zip", "ドラフトかテーマを開く"]];
  $("dropping").firstElementChild!.replaceChildren(...rows.flatMap(([a, b]) => [h("dt", {}, a), h("dd", {}, b)]));
}
addEventListener("dragover", (e) => {
  if (!e.dataTransfer?.types.includes("Files")) return; // 原稿の中で文字を動かすのは、ブラウザーに任せる
  e.preventDefault();
  if (document.body.classList.contains("is-over") || document.querySelector("dialog[open]")) return;
  drawDropping(); document.body.classList.add("is-over");
});
addEventListener("dragleave", (e) => { if (!e.relatedTarget) document.body.classList.remove("is-over"); });
addEventListener("drop", (e) => {
  document.body.classList.remove("is-over");
  if (!e.dataTransfer?.types.includes("Files")) return;
  e.preventDefault();
  if (document.querySelector("dialog[open]")) return;
    void dropped(e.dataTransfer).then((files) => openFiles(files));
});
narrow.addEventListener("change", () => { if (!$("work").hidden) { sheetOpen = undefined; draw(); requestAnimationFrame(first); } });
let wide = 0;
new ResizeObserver(() => { // スマホの向きを変えたら、最初のページを見せ直す
  const w = canvas.clientWidth, turned = narrow.matches && wide && w && w !== wide && !sheetOpen;
  $("tools").toggleAttribute("data-tight", !narrow.matches && w > 0 && w < 640);
  if (!narrow.matches && wide && w && w !== wide && !waiting) { desk.cam.x += (w - wide) / 2; desk.zoom(desk.cam.k, false); } // 境目を動かしても、真ん中に見えている所を保つ
  wide = w || wide;
  if (turned || (waiting && w)) first(); else drawRulers();
}).observe(canvas);
new MutationObserver(() => drawRulers()).observe(document.documentElement, { attributes: true, attributeFilter: ["data-mode"] }); // 明るさを変えたら、目盛りも描き直す
// スマホで文字を打つ間は、キーボードに隠れない高さに縮める
visualViewport?.addEventListener("resize", () => $("work").style.setProperty("--high", `${visualViewport!.height}px`));
const given = takeHandoff();
if (given) void receive(given); else { drawHome(); }
