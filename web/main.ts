// 画面。決めごと(Plan)を直すたびに、テーマ一式を作り直し、見本の原稿を Masugrid で変換して見せる。
import "../masugrid/web/zod.ts"; // いちばん先に読み込む
import { zipSync, strToU8 } from "fflate";
import { convert, SpecError, type TemplateSheet } from "../masugrid/src/index.ts";
import { xlsxName } from "../masugrid/web/filename.ts";
import { readSheets } from "../masugrid/web/preview.ts";
import { build, placeholders, TEMPLATE, type Kit } from "../src/build.ts";
import { blocks, guess, guessLeft, guessTexts, items, type Item, type Plan } from "../src/guess.ts";
import { fromFile, sound, toFile, type Draft } from "../src/draft.ts";
import { exampleOf, KEYS, labelOf, used } from "../src/keys.ts";
import { areaOf, clamp, framed, freeSpot, lift, partId, skipIds, type Box, type ImagePart, type Part } from "../src/parts.ts";
import { gridStep, readForm, starts, sum, type Form, type FormSheet, type Range } from "../src/read.ts";
import { frameParts, mainColor, recolor, scratch, stampPart, STARTS, turn, type Orientation, type Start } from "../src/scratch.ts";
import { guessLook, headingLook, rowAt, tableLook, type Column } from "../src/style.ts";
import { compose, partName, type Composed } from "./compose.ts";
import { check, color, field, h, maybeColor, seg, segRow, select, stepper } from "./dom.ts";
import { postPart } from "./post.ts";
import { onPage, paper, stage } from "./draw.ts";
import { dragging, overlay } from "./editor.ts";
import * as keep from "./keep.ts";
import { chips, FONTS, place, readImage, style, textPanel, type Ctx } from "./parts.ts";
import { save } from "./save.ts";
import example from "../examples/form.xlsx";
import corporate from "../themes/corporate-blue.yaml";
import formal from "../themes/formal.yaml";
import minimal from "../themes/minimal.yaml";
import modern from "../themes/modern.yaml";

const $ = (id: string) => document.getElementById(id)!;
type StepId = "cover" | "looks" | "compare" | "output";
interface Step { id: StepId; label: string; todo: string; can: string }
/** 手順と、その説明。はじめから作るときは、見比べる相手がないので3つになる */
const steps = (): Step[] => {
  const own = Boolean(plan.base), touch = matchMedia("(pointer: coarse)").matches;
  const move = touch ? "押して選んでから、指で動かします。右下の角で大きさを変えます。" : "ドラッグで動かし、右下の角で大きさを変えます。";
  return [
    { id: "cover", label: "表紙と枠", ...(own
      ? { todo: "表紙に載せるものと、置き場所を決めます。要るなら、毎ページの上に付く枠も作ります。", can: `${move}文字、項目、ロゴ、押印欄、四角、線を足したり消したりでき、文字と色も変えられます。` }
      : { todo: "文書ごとに変わる文字を選び、差し込む項目に変えます。見当は付けてあるので、違うところを直します。", can: `${move}文字、ロゴ、押印欄などを足したり、消したりもできます。` }) },
    { id: "looks", label: "見出しと表", ...(own
      ? { todo: "本文の見た目を決めます。まず基調の色を選ぶと、全体の色がそろいます。", can: "フォント、見出し1から3、表、変更履歴、目次、ヘッダーとフッターを変えられます。紙面にすぐ出ます。" }
      : { todo: "様式から読み取った見出しと表の見た目を確かめ、違うところを直します。", can: "「様式から選ぶ」を押すと、紙面の見出しや表を手本にできます。色やフォントを自分で選ぶこともできます。" }) },
    ...(own ? [] : [{ id: "compare" as const, label: "見比べる", todo: "元の様式と、できた Excel を見比べます。", can: "写せなかったところは、一覧に出ます。前の手順に戻れば、いつでも直せます。" }]),
    { id: "output", label: "書き出す", todo: "テーマに名前を付けて、保存します。", can: "見本の原稿を書き換えて、自分の文書でどう見えるかを試せます。直したくなったら、前の手順に戻れます。" },
  ];
};
type Sample = "h1" | "h2" | "h3" | "table";

let form: Form, plan: Plan;
let step: StepId = "cover", sheet = 0, shown = 0, after = true, zoom = 1;
let now: string | undefined; // 選んでいる部品か項目
let pick: Sample | undefined; // 様式から見た目を選んでいる途中
let manual: Record<string, string | null> = {}; // 画面で直した差し込み。見当を付け直しても残す。null は元の文字のまま
let own: string | undefined; // 直した見本の原稿
let result: { kit: Kit; xlsx: Uint8Array; sheets: TemplateSheet[]; warnings: string[] } | undefined;
let error = "", source = "";
const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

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
  if (work) draw(); else drawHome();
  scrollTo(0, 0);
}
async function begin(s: Start): Promise<void> {
  const next = await scratch(s, side);
  await flush();
  ({ form, plan } = next);
  source = s.id === "blank" ? "白紙から作っています" : `${s.name} をもとに作っています`;
  start();
}
/** 新しい様式か、新しい出発点で始める。at は、作りかけの続きのときだけ渡す */
function start(at?: Pick<Draft, "manual" | "own" | "step" | "sheet">, entry?: keep.Entry): void {
  clearTimeout(timer); count++; // 前のものを作り直している途中なら、捨てる
  manual = at?.manual ?? {}; own = at?.own; now = pick = result = undefined; shown = 0; after = true; error = "";
  step = steps().find((x) => x.id === at?.step)?.id ?? "cover";
  sheet = at?.sheet ?? Math.max(0, plan.cover >= 0 ? plan.cover : plan.body);
  undo.length = redo.length = 0; last = snap();
  kept = { id: entry?.id ?? keep.newId(), entry, form: entry && form, state: entry ? "saved" : "fresh" };
  drawState();
  go(true);
  void make();
}
/** 作りかけの続きを開く。開けなければ、今の画面のまま理由を返す */
async function resume(draft: Draft, entry?: keep.Entry): Promise<string | undefined> {
  await flush();
  const before = { form, plan, sheet };
  try {
    ({ form, plan, sheet } = draft);
    skipIds(plan.parts);
    build(form, plan); compose(form, plan, sheet); // 壊れたファイルなら、ここで止まる
  } catch (e) {
    console.error(e);
    ({ form, plan, sheet } = before);
    return "中身を読めません";
  }
  source = draft.source;
  start(draft, entry);
  return undefined;
}

/** 開けなかった理由などを、いま見ている画面の、押したボタンの近くに出す */
const say = (text: string, at = "refused") => { for (const id of ["file", "refused", "draft-refused"]) $(id).textContent = id === ($("work").hidden ? at : "file") ? text : ""; };
async function open(name: string, data: Uint8Array): Promise<void> {
  let next: Form, first: Plan;
  try {
    next = readForm(data);
    if (!next.sheets.some((s) => s.cells.size || s.shapes.length)) throw new SpecError("文字の入ったシートがありません");
    first = guess(next, name);
  } catch (e) {
    if (!(e instanceof SpecError)) console.error(e);
    say(`${name} を開けません。${e instanceof SpecError ? e.message : "パスワードの付いた Excel や、古い .xls ではないか確かめてください"}`);
    return;
  }
  say("");
  await flush();
  form = next; plan = first;
  source = data === SAMPLE ? "見本の様式（架空の会社）を取り込みました" : `${name}.xlsx を取り込みました`;
  start();
}
const SAMPLE = example as unknown as Uint8Array;

async function pickFile(file: File | undefined, at?: string): Promise<void> {
  if (!file) return;
  if (/\.zip$/i.test(file.name)) {
    let draft: Draft;
    try { draft = fromFile(new Uint8Array(await file.arrayBuffer())); } catch (e) {
      if (!(e instanceof SpecError)) console.error(e);
      return say(`${file.name} を開けません。${e instanceof SpecError ? e.message : "ファイルが壊れています"}`, at);
    }
    const why = await resume(draft);
    return say(why ? `${file.name} を開けません。${why}` : "", at);
  }
  if (!/\.xls[xm]$/i.test(file.name)) return say(`${file.name} は開けません。.xlsx か、作りかけの .zip を選んでください`, at);
  await open(file.name.replace(/\.xls[xm]$/i, ""), new Uint8Array(await file.arrayBuffer()));
}

// ---- 作りかけを残す

/** 今の作りかけ。form は、もう保存してある様式。fresh はまだ直していない、lost は保存できていない */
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
  const s = last, draft: Draft = { ...s, source, step, sheet };
  return writing = writing.then(async () => {
    try {
      const { entry, apart } = await keep.put(k.id, draft, k.entry?.mark, k.form === s.form);
      Object.assign(k, { id: entry.id, entry, form: s.form, state: "saved", apart: k.apart || apart });
    } catch (e) {
      const full = e instanceof DOMException && e.name === "QuotaExceededError";
      if (!full) console.warn(e);
      Object.assign(k, { state: "lost", why: full ? "保存する空きがありません" : "このブラウザーでは保存できません" });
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
/** 編集画面の上の、保存の様子 */
function drawState(): void {
  const k = kept!, box = $("state"), lost = k.state === "lost";
  box.className = lost ? "state is-lost" : "state";
  box.textContent = lost ? `作りかけを自動で保存できていません。${k.why}。閉じる前に、ファイルに保存してください`
    : k.state === "fresh" ? "直すと、作りかけをこのブラウザーの中に自動で保存します" : `${k.apart ? "別のタブでも直していたので、別の作りかけに分けました。" : ""}このブラウザーに保存しました（${when(k.entry!.at)}）`;
  if (lost) box.setAttribute("role", "alert"); else box.removeAttribute("role"); // 保存のたびに読み上げない
}
async function saveDraft(): Promise<void> {
  const name = `${fileBase()}-作りかけ.zip`, mine = last;
  try {
    await save(name, toFile({ ...last, source, step, sheet }), "application/zip");
    if (kept?.state === "lost" && mine === last) dirty = false; // ファイルに残したので、閉じるときに止めない
    say(`${name} を保存しました`);
  } catch (e) { say(e instanceof Error && /[ぁ-ん]/.test(e.message) ? e.message : "保存しませんでした"); }
}

let drawing = 0;
/** 入口の、作りかけの一覧。asking は、消してよいかを聞いているもの */
async function drawKept(asking?: string): Promise<void> {
  const turn = ++drawing;
  await flush();
  let list: keep.Entry[] = [], off = false;
  try { list = await keep.list(); } catch { off = true; }
  if (turn !== drawing) return; // 待つ間に、もう一度描き始めた
  const box = $("again"), here = Boolean(kept) && !list.some((e) => e.id === kept!.id); // 開いたが、保存していないもの
  const tell = async (text: string) => { await drawKept(); $("gone").textContent = text; $("gone").focus(); };
  const remove = (e: keep.Entry) => keep.drop(e.id).then(() => { if (kept?.id === e.id) forget(); return tell(`「${e.name}」を消しました`); }, () => tell("消せませんでした。ページを読み込み直してください"));
  const ask = async (e: keep.Entry, on: boolean) => { await drawKept(on ? e.id : undefined); document.getElementById(`${on ? "drop" : "ask"}-${e.id}`)?.focus(); };
  const row = (e: keep.Entry) => {
    const late = kept?.id === e.id && kept.state === "lost" ? "。最後の直しは保存できていません" : "";
    return h("li", {}, h("div", {}, h("strong", {}, e.name), h("small", {}, `${e.source}。${when(e.at)}に保存${late}`)),
      asking === e.id ? h("div", { className: "row", role: "group", "aria-label": `「${e.name}」を消す` }, h("span", {}, "消すと元に戻せません"),
        h("button", { type: "button", className: "button danger", id: `drop-${e.id}`, onclick: () => void remove(e) }, "消す"),
        h("button", { type: "button", className: "button", onclick: () => void ask(e, false) }, "やめる"))
      : h("div", { className: "row" }, h("button", { type: "button", className: "button primary", "aria-label": `「${e.name}」の続きから`, onclick: () => void carryOn(e).then((why) => why ? tell(why) : undefined) }, "続きから"),
        h("button", { type: "button", className: "button", id: `ask-${e.id}`, "aria-label": `「${e.name}」を消す`, onclick: () => void ask(e, true) }, "消す")));
  };
  const open = here && h("li", {}, h("div", {}, h("strong", {}, plan.name), h("small", {}, `${source}。${kept!.state === "fresh" ? "まだ直していません" : "保存できていません。新しく始めると消えます"}`)),
    h("div", { className: "row" }, h("button", { type: "button", className: "button primary", onclick: () => go(true) }, "作りかけに戻る")));
  box.hidden = !list.length && !here;
  box.replaceChildren(h("h2", {}, "作りかけ"), h("ul", {}, open, list.map(row)));
  $("gone").textContent = "";
  $("keep-off").hidden = !off;
}
function forget(): void {
  clearTimeout(timer); clearTimeout(wait); count++; wait = 0;
  dirty = false; kept = undefined; undo.length = redo.length = 0; result = undefined;
  form = { sheets: [] }; // 取り込んだ様式を、メモリーにも残さない
}
async function carryOn(e: keep.Entry): Promise<string | undefined> {
  if (kept?.entry?.mark === e.mark) { go(true); return undefined; } // このタブで開いたまま
  try {
    const found = await keep.load(e.id);
    if (!found) return `「${e.name}」は、もう消されています`;
    const why = sound(found.draft) ? await resume(found.draft, found.entry) : "中身を読めません";
    return why && `「${e.name}」を開けません。${why}`;
  } catch (x) { console.error(x); return `「${e.name}」を読めませんでした。ページを読み込み直してください`; }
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
  if (now?.startsWith("p") && !plan.parts.some((p) => p.id === now)) now = undefined;
  draw(); later();
}

// ---- 作り直す

let timer = 0, count = 0;
/** 直したあとに呼ぶ。続けて直している間は待つ */
function changed(redraw = false): void {
  record(redraw);
  if (redraw) draw(); else if (step === "cover") drawView();
  later();
}
function later(): void {
  keepSoon();
  clearTimeout(timer);
  timer = setTimeout(() => void make(), 250) as unknown as number;
}
async function make(): Promise<void> {
  const mine = ++count;
  try {
    const kit = build(form, plan);
    const warnings: string[] = [];
    const xlsx = await convert(own ?? kit.sample, {
      theme: "theme.yaml", onWarning: (m) => warnings.push(m),
      loadFile: async (path) => {
        if (path.endsWith("theme.yaml")) return strToU8(kit.theme);
        if (path.endsWith(TEMPLATE)) return kit.template;
        throw new SpecError(`${path} は、この画面では使えません`);
      },
    });
    if (mine !== count) return;
    result = { kit, xlsx, sheets: readSheets(xlsx), warnings };
    error = "";
  } catch (e) {
    if (mine !== count) return;
    if (!(e instanceof Error) || e.name === "TypeError") console.error(e);
    result = undefined;
    error = e instanceof Error ? e.message : String(e);
  }
  drawView();
  const live = document.activeElement;
  if (!(live && $("side").contains(live) && /^(INPUT|TEXTAREA|SELECT)$/.test(live.tagName))) drawSide(); // 書いている途中の欄は作り直さない
  else drawError();
}

// ---- 描く

function draw(): void { drawSteps(); drawView(); drawSide(); }

function tabs(box: HTMLElement, list: { label: string; note?: string }[], at: number, go: (i: number) => void): void {
  const left = box.scrollLeft;
  box.replaceChildren(...list.map(({ label, note }, i) => h("button", {
    type: "button", role: "tab", "aria-selected": String(i === at), tabIndex: i === at ? 0 : -1, onclick: () => go(i),
    onkeydown: (e: KeyboardEvent) => {
      const d = e.key === "ArrowRight" ? 1 : e.key === "ArrowLeft" ? -1 : 0;
      if (!d) return;
      e.preventDefault();
      go((i + d + list.length) % list.length);
      box.querySelector<HTMLElement>("[aria-selected=true]")?.focus();
    },
  }, label, note && h("small", {}, note))));
  box.scrollLeft = left;
}
function drawSteps(): void {
  const list = steps(), i = list.findIndex((x) => x.id === step), at = list[i]!;
  tabs($("steps"), list.map(({ label }, n) => ({ label: `${n + 1} ${label}` })), i, (n) => {
    const to = list[n]!.id;
    if (to === "looks" && step !== "looks") shown = Math.max(0, (result?.sheets ?? []).findIndex((x, i) => !(i === 0 && plan.cover >= 0) && ![plan.look.history.label, plan.look.toc.label].includes(x.name))); // 見出しと表は、本文を見ながら直す
    else if (to !== step) shown = 0;
    step = to; pick = undefined; draw();
  });
  const next = list[i + 1];
  $("guide").replaceChildren(
    h("dl", {}, h("dt", {}, "すること"), h("dd", {}, at.todo), h("dt", {}, "できること"), h("dd", {}, at.can)),
    ...(next ? [h("button", { type: "button", className: "button", onclick: () => { ($("steps").children[i + 1] as HTMLElement).click(); $("steps").scrollIntoView({ block: "nearest" }); } }, `次は「${next.label}」`)] : []));
  $("source").textContent = source;
}

const role = (i: number) => (i === plan.cover ? "表紙" : i === plan.body ? "ページ枠" : undefined);
interface Pair { label: string; before: number; after: number }
/** 元の様式と、できた Excel の、同じ役割のシートの組 */
function pairs(): Pair[] {
  const { history, toc } = plan.look, made = result?.sheets ?? [];
  const named = (name: string) => made.findIndex((s) => s.name === name);
  const fixed = [plan.cover >= 0 ? 0 : -1, history.use ? named(history.label) : -1, toc.use ? named(toc.label) : -1];
  const first = made.findIndex((_, i) => !fixed.includes(i));
  return [
    { label: "表紙", before: plan.cover, after: fixed[0]! },
    { label: history.label, before: form.sheets.findIndex((s) => /(改訂|変更|改定|更新)履歴/.test(s.name)), after: fixed[1]! },
    { label: toc.label, before: form.sheets.findIndex((s) => /目次/.test(s.name)), after: fixed[2]! },
    { label: "本文", before: plan.body, after: first },
  ].filter((p) => p.before >= 0 && p.after >= 0);
}

let onView = "";
function drawView(): void {
  if (dragging()) return; // 動かし終えたら、必ず描き直す
  const stages = $("stages"), bar = $("bar"), old = stages.querySelector(".stage");
  const at = step === "cover" || pick ? `cover ${sheet}` : `${step} ${shown}`, same = at === onView; // 同じ紙面を描き直すときだけ、見ていた場所を保つ
  onView = at;
  const [top, left] = same ? [old?.scrollTop ?? 0, old?.scrollLeft ?? 0] : [0, 0];
  const held = (document.activeElement as HTMLElement | null)?.closest<HTMLElement>(".spot[data-id]");
  bar.className = pick ? "bar is-picking" : "bar";
  const say = (text: string) => h("p", {}, text);
  const size = seg("表示の大きさ", [["全体", 1], ["中", 1.7], ["大", 2.8]] as const, zoom as 1, (z) => { zoom = z; drawView(); });
  const history = h("span", { className: "seg", role: "group", "aria-label": "やり直し" },
    h("button", { type: "button", disabled: !undo.length, onclick: () => back(undo, redo) }, "元に戻す"), h("button", { type: "button", disabled: !redo.length, onclick: () => back(redo, undo) }, "やり直す"));
  let views: { title?: string; el: HTMLElement }[] = [];

  if (step === "cover" || pick) {
    tabs($("tabs"), form.sheets.map((s, i) => ({ label: s.name, note: plan.base ? (role(i) ? undefined : "なし") : role(i) })), sheet, (i) => { sheet = i; now = undefined; draw(); });
    views = [{ el: pick || !role(sheet) ? original(sheet) : editing() }];
    bar.replaceChildren(...(pick
      ? [say(pick === "table" ? "表の見出しの行を、1マス押してください" : `見出し${pick[1]}の手本にする文字を押してください`), h("button", { type: "button", className: "button", onclick: () => { pick = undefined; draw(); } }, "やめる")]
      : [history, size, !role(sheet) && say(plan.base ? "いまは付けない設定です" : "このシートは雛形に入りません。見た目の手本としてだけ使います")].filter((x) => x !== false)));
  } else if (step === "compare") {
    const list = pairs();
    shown = Math.min(shown, Math.max(0, list.length - 1));
    tabs($("tabs"), list, shown, (i) => { shown = i; drawView(); });
    const p = list[shown];
    const wide = matchMedia("(min-width: 1500px)").matches;
    const both = p && [{ title: "元の様式", el: original(p.before) }, { title: "できた Excel", el: made(p.after) }];
    views = !both ? [] : wide ? both : [both[after ? 1 : 0]!];
    bar.replaceChildren(wide || !p ? say("左が元の様式、右ができた Excel") : seg("見比べる", [["元の様式", false], ["できた Excel", true]] as const, after as true, (v) => { after = v; drawView(); }), size);
  } else {
    const list = result?.sheets ?? [];
    shown = Math.min(shown, Math.max(0, list.length - 1));
    tabs($("tabs"), list.map((s) => ({ label: s.name })), shown, (i) => { shown = i; drawView(); });
    views = list[shown] ? [{ el: made(shown) }] : [];
    bar.replaceChildren(...(step === "looks" ? [history] : [say("見本の原稿を、作ったテーマで変換した Excel")]), size);
  }
  stages.className = views.length > 1 ? "stages is-pair" : "stages";
  stages.replaceChildren(...(views.length ? views.map(({ title, el }) => h("figure", {}, title && views.length > 1 && h("figcaption", {}, title), el)) : [h("p", { className: error ? "wait error" : "wait" }, error || "作っています")]));
  for (const s of stages.querySelectorAll(".stage")) s.dispatchEvent(new Event("fit"));
  const box = stages.querySelector(".stage");
  if (box) { box.scrollTop = top; box.scrollLeft = left; }
  if (held && now) stages.querySelector<HTMLElement>(`.spot[data-id="${now}"]`)?.focus({ preventScroll: true });
}

function made(i: number): HTMLElement {
  const s = onPage(result!.sheets[i]!);
  return stage(paper(s), sum(s.colPx), sum(s.rowPx), zoom, `できた Excel の「${s.name}」`);
}

/** 元の様式。手本を選ぶ間は、選べるマスを重ねる */
function original(i: number): HTMLElement {
  const s = onPage(form.sheets[i]!), el = paper(s);
  const xs = starts(s.colPx), ys = starts(s.rowPx);
  if (pick) for (const { text, range: r } of blocks(s)) {
    if (!text.trim()) continue;
    const b = h("button", { type: "button", className: "spot", "aria-label": text, onclick: () => take(s, r) });
    Object.assign(b.style, { left: `${xs[r.col]}px`, top: `${ys[r.row]}px`, width: `${xs[r.col + r.cols]! - xs[r.col]!}px`, height: `${ys[r.row + r.rows]! - ys[r.row]!}px` });
    el.append(b);
  }
  return stage(el, xs.at(-1)!, ys.at(-1)!, zoom, `元の様式の「${s.name}」`);
}

let view: Composed;
/** 部品を置ける高さ。ページ枠では、枠の下の端まで */
const limit = () => (sheet === plan.body ? starts(view.sheet.rowPx)[plan.frame]! : view.height);
/** 表紙とページ枠の編集画面 */
function editing(): HTMLElement {
  view = compose(form, plan, sheet);
  if (sheet === plan.body) guides(view.el, view.sheet, starts(view.sheet.colPx), starts(view.sheet.rowPx));
  overlay(view, {
    now, flagged: result?.kit.lost ?? [], height: limit(), choose,
    part: (id) => plan.parts.find((p) => p.id === id) ?? lift(form, plan, id),
    move: (id, box: Box) => { Object.assign(partOf(id), box); changed(true); },
    remove, settled: drawView,
  });
  return stage(view.el, view.width, view.height, zoom, `「${view.sheet.name}」の編集`, true);
}
/** 部品。様式にもとからあるものなら、部品に置き換える */
function partOf(id: string): Part {
  let p = plan.parts.find((x) => x.id === id);
  if (!p) { p = lift(form, plan, id)!; plan.gone.push(id); plan.parts.push(p); }
  now = p.id;
  return p;
}
function remove(id: string): void {
  const i = plan.parts.findIndex((p) => p.id === id);
  if (i >= 0) plan.parts.splice(i, 1); else plan.gone.push(id);
  now = undefined;
  changed(true);
}
function guides(el: HTMLElement, s: FormSheet, xs: number[], ys: number[]): void {
  const y = ys[plan.frame]!, l = xs[plan.left]!, r = xs[xs.length - 1 - plan.right]!;
  const frame = h("div", { className: "mark" }, h("b", { style: "right:0;bottom:0" }, `ここまで ${plan.frame} 行が毎ページの枠`));
  Object.assign(frame.style, { left: "0", top: "0", width: `${xs.at(-1)}px`, height: `${y}px`, borderBottomWidth: "3px" });
  const body = h("div", { className: "mark" }, h("b", { style: "left:0;top:0" }, "本文が入る幅"));
  Object.assign(body.style, { left: `${l}px`, top: `${y + 6}px`, width: `${r - l}px`, height: `${Math.max(0, Math.min(ys.at(-1)! - y - 12, 400))}px`, borderInlineWidth: "2px", borderStyle: "dashed" });
  el.append(body, frame);
}

function choose(id: string | undefined): void {
  now = id;
  draw();
  const spot = id && $("stages").querySelector<HTMLElement>(`.spot[data-id="${id}"]`), box = spot && spot.closest(".stage");
  if (!spot || !box) return;
  spot.focus({ preventScroll: true });
  const [a, b] = [spot.getBoundingClientRect(), box.getBoundingClientRect()];
  if (a.top < b.top || a.bottom > b.bottom) box.scrollTop += a.top - b.top - Math.max(12, (b.height - a.height) / 2);
  if (matchMedia("(max-width: 960px)").matches && $("side").getBoundingClientRect().top > innerHeight * 0.75) $("bar").scrollIntoView({ block: "start", behavior: "smooth" });
}
function take(s: FormSheet, r: Range): void {
  const { look } = plan;
  if (pick === "table") { look.table = tableLook(s, rowAt(s, r)); look.found.table = true; }
  else if (pick) {
    const i = Number(pick[1]) - 1;
    look.headings[i] = { ...headingLook(s, r), indent: look.headings[i]!.indent };
    look.found[pick] = true;
  }
  pick = undefined;
  changed(true);
}

// ---- 右の欄

function drawError(): void {
  $("side").querySelector(".error")?.remove();
  if (error) $("side").prepend(h("p", { className: "error", role: "alert" }, error));
}
function drawSide(): void {
  const side = $("side"), open = [...side.querySelectorAll("details[open]")].map((d) => (d as HTMLElement).dataset.name);
  side.replaceChildren(...{ cover: inserts, looks, compare, output }[step]());
  for (const d of side.querySelectorAll("details")) if (open.includes(d.dataset.name)) d.open = true;
  drawError();
}
const part = (...kids: Parameters<typeof h>[2][]): HTMLElement => h("div", {}, ...kids);
const fold = (name: string, title: string, note: string | undefined, ...kids: Parameters<typeof h>[2][]): HTMLElement =>
  h("details", { "data-name": name }, h("summary", {}, h("span", {}, title, note && h("span", { className: "found" }, ` ${note}`))), ...kids);

// 1 表紙と枠

/** 選んでいるものの、直せるところ */
function selected(): HTMLElement[] | undefined {
  if (!now) return undefined;
  const item = items(form, plan, sheet).find((i) => i.id === now), part = plan.parts.find((p) => p.id === now) ?? (item && lift(form, plan, now));
  if (!part) return undefined;
  const c: Ctx = {
    step: gridStep(view.sheet), width: view.width, height: limit(),
    change: (panel) => { if (item && !plan.parts.includes(part)) { plan.gone.push(item.id); plan.parts.push(part); now = part.id; } changed(panel); },
    pickImage: (p) => chooseImage((data) => { p.height = (p.width * data.height) / data.width; p.data = data.data; p.ext = data.ext; Object.assign(p, clamp(p, view.width, limit())); c.change(true); }),
  };
  const lost = result?.kit.lost.includes(part.id);
  const plainBox = part.kind === "image" || (part.kind === "text" && !part.text.trim());
  const order = (to: "push" | "unshift") => { plan.parts.splice(plan.parts.indexOf(part), 1); plan.parts[to](part); changed(true); };
  return [
    h("div", {}, h("div", { className: "title" }, h("h2", {}, partName(part)), h("button", { type: "button", className: "link", onclick: () => choose(undefined) }, "一覧に戻る")),
      lost && h("p", { className: "error" }, "ほかの文字と重なっているか、紙の外に出ているので、Excel に入りません。動かすか、小さくしてください"),
      h("div", { className: "row" },
        h("button", { type: "button", className: "button", onclick: () => remove(now!) }, "消す"),
        h("button", { type: "button", className: "button", onclick: () => {
          const { from: _, ...rest } = copy(part), step = gridStep(view.sheet);
          const next = { ...rest, id: partId() } as Part;
          Object.assign(next, clamp({ ...next, x: next.x + step.x, y: next.y + next.height }, view.width, limit()));
          plan.parts.push(next); now = next.id; changed(true);
        } }, "複製"),
        !item && plainBox && [h("button", { type: "button", className: "button", onclick: () => order("push") }, "前に出す"), h("button", { type: "button", className: "button", onclick: () => order("unshift") }, "後ろに送る")],
        part.from && !item && h("button", { type: "button", className: "button", onclick: () => { plan.parts.splice(plan.parts.indexOf(part), 1); plan.gone = plan.gone.filter((id) => id !== part.from); now = part.from; changed(true); } }, "取り込んだ形に戻す"))),
    ...(item && item.picture === undefined ? [editor(item)] : part.kind === "text" ? textPanel(part, c) : []),
    ...style(part, c).filter((x) => x !== false),
    place(part, c),
  ];
}

const image = $("image") as HTMLInputElement;
let onImage: (data: Pick<ImagePart, "data" | "ext" | "width" | "height"> & { name: string }) => void;
function chooseImage(done: typeof onImage): void { onImage = done; image.click(); }
image.addEventListener("change", () => {
  const file = image.files?.[0];
  image.value = "";
  if (file) readImage(file).then((data) => onImage({ ...data, name: file.name.replace(/\.[^.]+$/, "") }), () => { error = `${file.name} は、画像として読めません`; drawError(); error = ""; });
});

type Adding = "text" | "key" | "image" | "stamps" | "box" | "line";
/** 部品を足す。空いているところを探して置く */
function add(kind: Adding): void {
  if (kind === "image") return chooseImage(({ data, ext, width, height, name }) => { const k = Math.min(1, 200 / width, 100 / height); put({ kind, data, ext, alt: name }, width * k, height * k); });
  const { look } = plan, edge = { line: look.table.line, color: look.table.lineColor }, font = { size: look.size, color: look.color }, plainText = { kind: "text" as const, h: "left" as const, v: "center" as const, fill: null, border: {}, font };
  if (kind === "text") return put({ ...plainText, text: "文字を入力" }, 200, 40);
  if (kind === "box") return put({ ...plainText, text: "", border: framed("box", edge) }, 200, 100);
  if (kind === "line") return put({ ...plainText, text: "", border: framed("bottom", edge) }, 300, 20);
  if (kind === "stamps") { const { id: _, sheet: __, x: ___, y: ____, width, height, ...rest } = stampPart(look, { x: 0, y: 0, width: 240, height: 100 }, ["承認", "審査", "作成"]); return put(rest, width, height); }
  const taken = placeholders(form, plan), key = ["title", "document_id", "version", "date", "author", ...KEYS.map((k) => k.key)].find((k) => !taken.includes(k)) ?? "title";
  put({ ...plainText, text: `{{${key}}}`, border: framed("box", edge), label: { text: labelOf(key), width: 100, font: { size: 9, color: look.table.headColor }, fill: look.table.headFill } }, 300, 40);
}
type Blank<T> = T extends Part ? Omit<T, "id" | "sheet" | keyof Box> : never;
function put(part: Blank<Part>, width: number, height: number): void {
  const step = gridStep(view.sheet), fit = (v: number, by: number) => (part.kind === "image" ? v : Math.max(1, Math.round(v / by)) * by), bottom = limit();
  const size = { width: Math.min(fit(width, step.x), view.width), height: Math.min(fit(height, step.y), bottom) };
  const p = { ...part, id: partId(), sheet, ...freeSpot(size, view.spots.filter((s) => !s.hollow).map((s) => s.box), view.sheet, bottom) } as Part;
  plan.parts.push(p);
  record(true); later();
  choose(p.id);
}

function inserts(): HTMLElement[] {
  const s = form.sheets[sheet]!, all = role(sheet) ? items(form, plan, sheet) : [];
  const chosen = role(sheet) && selected();
  if (chosen) return chosen;
  const out: HTMLElement[] = [];

  if (role(sheet)) out.push(part(h("h2", {}, "部品を足す"), h("p", { className: "hint" }, "足したあとに、置き場所と中身を直せます"), h("div", { className: "adds" },
    ([["text", "文字", "いつも同じ文字"], ["key", "項目", "文書ごとに変わる値"], ["image", "ロゴ", "画像のファイル"], ["stamps", "押印欄", "承認、審査など"], ["box", "四角", "枠や色の帯"], ["line", "線", "区切りの線"]] as const).map(([kind, name, note]) =>
      h("button", { type: "button", onclick: () => add(kind) }, h("strong", {}, name), h("small", {}, note))))));

  if (role(sheet)) {
    const own = plan.parts.filter((p) => p.sheet === sheet), lost = result?.kit.lost ?? [];
    const set = all.filter((i) => plan.texts[i.id] !== undefined || used(i.text).length), rest = all.filter((i) => !set.includes(i) && (i.text || i.picture !== undefined));
    const row = (id: string, name: string, note: string) => h("li", {}, h("button", { type: "button", onclick: () => choose(id) }, h("span", {}, name), h("em", {}, note)));
    const line = (i: Item) => row(i.id, i.picture !== undefined ? "画像" : i.text.replace(/\s+/g, " ") || "空のマス", used(plan.texts[i.id] ?? i.text).map(labelOf).join("・") || (plan.texts[i.id] !== undefined ? "書き換え" : ""));
    const parts = own.map((p) => row(p.id, partName(p), lost.includes(p.id) ? "入りません" : p.from ? "動かした" : ""));
    out.push(part(h("h2", {}, plan.base ? `置いてあるもの ${own.length} 個` : `差し込むところと、足したもの ${set.length + own.length} か所`), set.length + own.length ? h("ul", { className: "list" }, set.map(line), parts) : h("p", { className: "hint" }, plan.base ? "まだ何もありません" : "紙面のマスを押して、差し込む項目を選んでください")));
    if (rest.length) out.push(fold("rest", "そのまま残すもの", `${rest.length} か所`, h("ul", { className: "list" }, rest.map(line))));
  }
  out.push(...(plan.base ? papers() : [roles(s)]));
  if (sheet === plan.cover) out.push(range());
  const keys = [...new Set(["title", ...placeholders(form, plan)])];
  out.push(fold("values", "見本に入れる値", `${keys.length} 項目`, h("p", { className: "hint" }, "紙面で試すための値です。実際の文書では、Markdown の先頭（front matter）に書きます"), h("div", { className: "values" }, keys.flatMap((k) => [
    h("label", { htmlFor: `v-${k}` }, labelOf(k), h("small", {}, k)),
    h("input", { id: `v-${k}`, value: plan.samples[k] || exampleOf(k), oninput: (e: Event) => { plan.samples[k] = (e.target as HTMLInputElement).value; changed(); } }),
  ]))));
  return out;
}
/** 取り込んだ様式の、シートの使い方 */
function roles(s: FormSheet): HTMLElement {
  const use = select([["cover", "表紙"], ["body", "ページ枠（毎ページの上に付く部分）"], ["", "雛形に入れない"]], sheet === plan.cover ? "cover" : sheet === plan.body ? "body" : "", (v) => {
    if (plan.cover === sheet) plan.cover = -1;
    if (plan.body === sheet) { plan.body = -1; plan.frame = 0; }
    if (v === "cover") plan.cover = sheet;
    if (v === "body") { plan.body = sheet; plan.frame = s.titleRows || Math.min(3, s.rowPx.length); plan.left = guessLeft(s, plan.frame); plan.right = 1; }
    plan.look = { ...guessLook(form, plan.cover, plan.body, plan.frame) };
    again();
  });
  return part(h("h2", {}, "シートの使い方"), field(`「${s.name}」は`, use), sheet === plan.body && [stepper("枠の行数", plan.frame, [0, Math.min(40, s.rowPx.length - 1)], (v) => { plan.frame = v; again(); }), gaps()]);
}
const gaps = () => [
  stepper("本文の左の空き", plan.left, [0, 20], (v) => { plan.left = v; changed(); }),
  stepper("本文の右の空き", plan.right, [0, 20], (v) => { plan.right = v; changed(); }),
];
/** はじめから作るときの、用紙と、表紙とページ枠の有無 */
function papers(): HTMLElement[] {
  const cover = sheet === 0, orientation = form.sheets[0]!.orientation;
  return [part(h("h2", {}, cover ? "表紙" : "ページ枠"),
    cover ? check("表紙を付ける", plan.cover === 0, (v) => { plan.cover = v ? 0 : -1; now = undefined; changed(true); }) : [
      h("p", { className: "hint" }, "文書名や文書番号を、毎ページの上に枠で入れます。付けないときは、ヘッダーに小さく印刷します"),
      check("ページ枠を付ける", plan.body === 1, (v) => {
        plan.body = v ? 1 : -1; now = undefined;
        if (v && !plan.parts.some((p) => p.sheet === 1)) { const f = frameParts(plan.look, 1, form.sheets[1]!.colPx.length); plan.frame = f.frame; plan.parts.push(...f.parts); }
        if (plan.bars) plan.bars.header = v ? { left: "", center: "", right: "" } : { left: "{{title}} {{subtitle}}", center: "", right: "{{document_id}}" };
        if (v && !plan.frame) plan.frame = 3;
        changed(true);
      }),
      plan.body === 1 && [stepper("枠の高さ（行）", plan.frame, [1, 15], (v) => { plan.frame = v; changed(); }), gaps()],
    ],
    segRow("用紙の向き", [["縦", "portrait"], ["横", "landscape"]] as const, orientation, (v) => { if (v !== form.sheets[0]!.orientation) { form = turn(form, plan, v); changed(true); } }))];
}
/** 表紙の印刷範囲 */
function range(): HTMLElement {
  const area = areaOf(form, plan, sheet), auto = !plan.area[sheet];
  const set = (over: Partial<typeof area>) => { plan.area[sheet] = { ...areaOf(form, plan, sheet), ...over }; const fresh = !$("side").querySelector("#auto"); changed(fresh); };
  return part(h("h2", {}, "印刷範囲"), h("p", { className: "hint" }, auto ? "紙の1ページ分に合わせてあります。中身が少なくても、下まで紙面を取ります" : "この大きさまで紙面を取り、1ページに収めて印刷します"),
    stepper("縦（行）", area.rows, [5, 300], (rows) => set({ rows })), stepper("横（列）", area.cols, [5, 150], (cols) => set({ cols })),
    !auto && h("div", { className: "row" }, h("button", { type: "button", className: "button", id: "auto", onclick: () => { delete plan.area[sheet]; changed(true); } }, "1ページ分に戻す")));
}
/** 使うシートや枠の行数が変わったので、差し込みの見当を付け直す */
function again(): void {
  const { samples } = plan;
  plan.texts = {}; plan.samples = {};
  guessTexts(form, plan);
  for (const [id, v] of Object.entries(manual)) { if (v === null) delete plan.texts[id]; else plan.texts[id] = v; }
  plan.samples = { ...plan.samples, ...samples };
  changed(true);
}
function editor(item: Item): HTMLElement {
  const text = plan.texts[item.id] ?? item.text;
  const set = (v: string) => { if (v === item.text) delete plan.texts[item.id]; else plan.texts[item.id] = v; manual[item.id] = v === item.text ? null : v; };
  const input = h("textarea", { value: text, rows: Math.min(6, text.split("\n").length + 1), oninput: () => { set(input.value); changed(); } });
  return part(
    h("h2", {}, "差し込む項目"),
    h("p", { className: "hint" }, item.text ? `元の文字: ${item.text.replace(/\n/g, " / ")}` : "元は空のマスです", item.formula !== undefined && `（数式 =${item.formula}）`),
    chips(text, (key) => { if (item.text.trim() && !item.text.includes("\n") && !used(item.text).length) plan.samples[key] ||= item.text.trim(); set(`{{${key}}}`); changed(true); }),
    field("入る文字", input),
    h("p", { className: "hint" }, "「第{{version}}版」のように、文字と混ぜて書けます。項目の名前は自由に増やせます"),
    h("div", { className: "row" }, h("button", { type: "button", className: "button", onclick: () => { set(item.text); changed(true); } }, "元の文字に戻す"), h("button", { type: "button", className: "button", onclick: () => { set(""); changed(true); } }, "空にする")),
  );
}

/** 2 見出しと表 */
const LINES: [string, string][] = [["", "なし"], ["hair", "極細"], ["thin", "細い"], ["medium", "中くらい"], ["thick", "太い"], ["double", "二重"], ["dotted", "点線"]];
/** 基調の色の見本 */
const COLORS: [string, string][] = [["1F3864", "紺"], ["1F5FB0", "青"], ["17645A", "深い緑"], ["7A1F2B", "えんじ"], ["4B2E83", "紫"], ["8A4B14", "茶"], ["262626", "墨"]];
const from = (what: Sample) => !plan.base && h("button", { type: "button", className: "button", onclick: () => { pick = what; if (sheet === plan.cover) sheet = Math.max(0, plan.body); draw(); $("bar").scrollIntoView({ block: "nearest" }); } }, "様式から選ぶ");
const seen = (ok: boolean) => (plan.base ? undefined : ok ? "様式から読み取り済み" : "様式に見つからず、仮の形");

function looks(): HTMLElement[] {
  const { look } = plan;
  const line = (label: string, value: string | null, change: (v: string) => void, none = true) => field(label, select(none ? LINES : LINES.slice(1), value ?? "", change, { className: "half" }), true);
  const bars = plan.bars;
  return [
    part(h("h2", {}, "基調の色"), h("p", { className: "hint" }, "章の見出しの色です。同じ系統の色も、表紙と一緒に変わります"),
      h("div", { className: "colors", role: "group", "aria-label": "基調の色の見本" }, COLORS.map(([c, name]) => { const b = h("button", { type: "button", "aria-label": name, title: name, "aria-pressed": String(mainColor(plan) === c), onclick: () => { recolor(plan, c); changed(true); } }); b.style.background = `#${c}`; return b; })),
      color("ほかの色", mainColor(plan), (v) => { recolor(plan, v); changed(true); })),
    part(h("h2", {}, "本文"),
      field("フォント", select([...new Set([look.font, ...FONTS])].map((f) => [f, f]), look.font, (v) => { look.font = v; changed(); })),
      stepper("文字の大きさ", look.size, [8, 14], (v) => { look.size = v; changed(); }, 0.5),
      color("文字の色", look.color, (v) => { look.color = v; changed(); })),
    ...look.headings.map((x, i) => {
      const id = `h${i + 1}` as "h1" | "h2" | "h3";
      return fold(id, `見出し${i + 1}`, seen(look.found[id]), from(id),
        stepper("文字の大きさ", x.size, [6, 40], (v) => { x.size = v; changed(); }),
        stepper("高さ（行）", x.rows, [1, 5], (v) => { x.rows = v; changed(); }),
        stepper("字下げ（マス）", x.indent, [0, 5], (v) => { x.indent = v; changed(); }),
        check("太字", x.bold, (v) => { x.bold = v; changed(); }),
        color("文字の色", x.color, (v) => { x.color = v; changed(); }),
        maybeColor("塗り", x.fill, (v) => { x.fill = v; changed(); }),
        maybeColor("左の帯", x.barColor, (v) => { x.barColor = v; changed(); }),
        line("下の線", x.line, (v) => { x.line = (v || null) as typeof x.line; changed(); }),
        color("線の色", x.lineColor, (v) => { x.lineColor = v; changed(); }));
    }),
    fold("table", "表", seen(look.found.table), from("table"),
      maybeColor("見出しの塗り", look.table.headFill, (v) => { look.table.headFill = v; changed(); }),
      color("見出しの文字の色", look.table.headColor, (v) => { look.table.headColor = v; changed(); }),
      check("見出しを太字", look.table.headBold, (v) => { look.table.headBold = v; changed(); }),
      check("見出しを中央にそろえる", look.table.headAlign === "center", (v) => { look.table.headAlign = v ? "center" : "column"; changed(); }),
      check("縦の線", look.table.sides, (v) => { look.table.sides = v; changed(); }),
      line("線の種類", look.table.line, (v) => { look.table.line = v as typeof look.table.line; changed(); }, false),
      color("線の色", look.table.lineColor, (v) => { look.table.lineColor = v; changed(); })),
    fold("history", "変更履歴", look.history.use ? seen(look.found.history) : "付けない",
      check("変更履歴のシートを付ける", look.history.use, (v) => { look.history.use = v; changed(true); }),
      look.history.use && [
        field("シートの名前", h("input", { value: look.history.label, onchange: (e: Event) => { const v = (e.target as HTMLInputElement).value.trim(); if (v) look.history.label = v; changed(); } })),
        stepper("空の行を含めた行数", look.history.rows, [0, 60], (v) => { look.history.rows = v; changed(); }),
        columns(),
      ]),
    fold("toc", "目次", look.toc.use ? "付ける" : "付けない",
      check("目次のシートを付ける", look.toc.use, (v) => { look.toc.use = v; changed(true); }),
      look.toc.use && field("シートの名前", h("input", { value: look.toc.label, onchange: (e: Event) => { const v = (e.target as HTMLInputElement).value.trim(); if (v) look.toc.label = v; changed(); } }))),
    ...(bars ? [fold("bars", "ヘッダーとフッター", undefined, h("p", { className: "hint" }, "印刷したときに、紙の上と下に出ます。この画面の紙面には出ません。{{title}} のような項目と、ページ番号の {{page}}、総ページ数の {{pages}} が使えます"),
      ([["header", "上"], ["footer", "下"]] as const).map(([bar, name]) => ([["left", "左"], ["center", "中央"], ["right", "右"]] as const).map(([at, where]) =>
        field(`${name}の${where}`, h("input", { value: bars[bar][at], className: "half", oninput: (e: Event) => { bars[bar][at] = (e.target as HTMLInputElement).value; changed(); } }), true))))] : []),
  ];
}
const FIELDS: [string, string][] = [["no", "通し番号"], ["version", "版"], ["date", "日付"], ["kind", "区分"], ["place", "箇所"], ["description", "内容"], ["reason", "理由"], ["author", "担当"], ["approver", "承認"], ["reviewer", "確認"]];
const STANDARD: Column[] = [["版", "version", 4], ["日付", "date", 5], ["担当", "author", 5], ["改訂内容", "description", 16]].map(([label, field, width]) => ({ label, field, width, align: "left" }) as Column);

function columns(): HTMLElement {
  const { history } = plan.look;
  const list = history.columns;
  if (!list) return part(h("p", { className: "hint" }, "列は、版、日付、担当、改訂内容の4つです"), h("div", { className: "row" }, h("button", { type: "button", className: "button", onclick: () => { history.columns = structuredClone(STANDARD); changed(true); } }, "列を変える")));
  return part(h("h3", {}, "列"), h("p", { className: "hint" }, "見出し、入れる値、幅（マス）の順です"), h("ul", { className: "columns" }, list.map((c, i) => {
    const free = FIELDS.some(([f]) => f === c.field) ? [] : [[c.field, c.field] as [string, string]];
    return h("li", {},
      h("input", { value: c.label, "aria-label": `${i + 1}列目の見出し`, oninput: (e: Event) => { c.label = (e.target as HTMLInputElement).value; changed(); } }),
      select([...FIELDS, ...free], c.field, (v) => { c.field = v; changed(); }, { "aria-label": `${i + 1}列目に入れる値` }),
      h("input", { type: "number", inputMode: "numeric", min: 1, max: 60, value: String(c.width ?? 4), "aria-label": `${i + 1}列目の幅`, oninput: (e: Event) => { const v = Math.round(Number((e.target as HTMLInputElement).value)); if (v >= 1 && v <= 100) { c.width = v; changed(); } } }),
      h("button", { type: "button", "aria-label": `${c.label}の列を消す`, disabled: list.length < 2, onclick: () => { list.splice(i, 1); changed(true); } }, "×"));
  })), h("div", { className: "row" }, h("button", { type: "button", className: "button", onclick: () => {
    const free = FIELDS.find(([f]) => !list.some((c) => c.field === f)) ?? [`column${list.length + 1}`, "列"];
    list.push({ label: free[1], field: free[0], width: 4, align: "left" });
    changed(true);
  } }, "列を足す")));
}

/** 3 見比べる */
function compare(): HTMLElement[] {
  const notes = [...(result?.kit.notes ?? []), ...(result?.warnings ?? [])];
  return [
    part(h("h2", {}, "元と違うところ"), notes.length ? h("ul", { className: "notes" }, notes.map((n) => h("li", {}, n))) : h("p", { className: "hint" }, result ? "写せなかったものや、変えたところはありません" : "作り終えると、ここに出ます")),
    part(h("h2", {}, "いつも違うところ"), h("ul", { className: "notes" }, ["本文の中身は、見本の原稿です", "図形の影、角の丸み、グラフは写しません", "目次の段組みと、見出し番号の形は Masugrid の形になります", "数式は、差し込みか、元の値に置き換えます"].map((n) => h("li", {}, n)))),
  ];
}

/** 書き出すファイルの名前の、拡張子を除いたもの */
const fileBase = () => xlsxName(plan.name)?.replace(/\.xlsx$/, "") ?? "theme";

/** 4 書き出す */
function output(): HTMLElement[] {
  const status = h("p", { className: "hint", role: "status" });
  const base = fileBase;
  const put = (label: string, className: string, file: () => [string, Uint8Array | string, string]) => h("button", { type: "button", className: `button ${className}`, disabled: !result, onclick: () => {
    if (!result) return;
    const [name, data, type] = file();
    status.textContent = "";
    save(name, data, type).then(() => { status.textContent = `${name} を書き出しました`; }, (e: unknown) => { status.textContent = e instanceof Error && /[ぁ-ん]/.test(e.message) ? e.message : "保存しませんでした"; });
  } }, label);
  const kit = result?.kit;
  const area = h("textarea", { id: "sample", spellcheck: false, value: own ?? kit?.sample ?? "", "aria-label": "見本の原稿", oninput: () => { own = area.value; changed(); } });
  return [
    part(field("テーマの名前", h("input", { value: plan.name, oninput: (e: Event) => { const v = (e.target as HTMLInputElement).value.trim(); if (v) { plan.name = v; changed(); } } })),
      h("div", { className: "row" }, put("テーマ一式を書き出す（zip）", "download", () => {
        const dir = base(), mtime = new Date();
        return [`${dir}.zip`, zipSync({ [`${dir}/theme.yaml`]: strToU8(result!.kit.theme), [`${dir}/${TEMPLATE}`]: result!.kit.template, [`${dir}/sample.md`]: strToU8(own ?? result!.kit.sample) }, { mtime }), "application/zip"];
      })), status,
      h("div", { className: "files" },
        put("theme.yaml", "", () => ["theme.yaml", kit!.theme, "application/yaml"]), put(TEMPLATE, "", () => [TEMPLATE, kit!.template, XLSX]),
        put("sample.md", "", () => ["sample.md", own ?? kit!.sample, "text/markdown"]), put("変換した Excel", "", () => [`${base()}-sample.xlsx`, result!.xlsx, XLSX]))),
    part(postPart(form, plan, kit)),
    part(h("h2", {}, "使い方"), h("p", { className: "hint" }, "プレイグラウンドで、原稿と一緒に theme.yaml と template.xlsx を選びます。コマンドでは、次のように使います。"),
      h("pre", { className: "code", tabIndex: 0 }, `masugrid spec.md --theme ${/[\s&;|<>()$`"'\\]/.test(base()) ? `"${base()}/theme.yaml"` : `${base()}/theme.yaml`}`),
      plan.look.history.use && (plan.look.history.columns || plan.look.history.rows > 0) && h("p", { className: "hint" }, "変更履歴の列や行数を変えたテーマは、npm の 0.2.0 ではまだ使えません。その次の版から使えます。")),
    (kit?.notes.length ?? 0) > 0 && Boolean(plan.base) ? part(h("h2", {}, "気を付けるところ"), h("ul", { className: "notes" }, kit!.notes.map((n) => h("li", {}, n)))) : part(h("p", { className: "hint" }, "theme.yaml は見た目の設定、template.xlsx は表紙とページ枠、sample.md は見本の原稿です")),
    fold("yaml", "theme.yaml の中身", undefined, h("pre", { className: "code", tabIndex: 0 }, kit?.theme ?? "")),
    fold("sample", "見本の原稿", own === undefined ? undefined : "直したもの", h("p", { className: "hint" }, "直すと、左の紙面に反映されます。Mermaid の図は、この画面では使えません。"), area,
      own !== undefined && h("button", { type: "button", className: "link", onclick: () => { own = undefined; changed(true); } }, "元の見本に戻す")),
  ];
}

// ---- 始める

const picker = $("picker") as HTMLInputElement;
$("open").addEventListener("click", () => picker.click());
picker.addEventListener("change", () => { void pickFile(picker.files?.[0]); picker.value = ""; });
$("example").addEventListener("click", () => void open("画面設計書", SAMPLE));
$("leave").addEventListener("click", () => go(false));
$("file-save").addEventListener("click", () => void saveDraft());
const draftPicker = $("draft-picker") as HTMLInputElement;
$("draft-open").addEventListener("click", () => draftPicker.click());
draftPicker.addEventListener("change", () => { void pickFile(draftPicker.files?.[0], "draft-refused"); draftPicker.value = ""; });
document.addEventListener("visibilitychange", () => { if (document.hidden) void flush(); else if (!$("home").hidden) void drawKept(); });
addEventListener("pagehide", () => void flush());
// 書き終わっていない間と、保存できていないときだけ、閉じる前に確かめる
addEventListener("beforeunload", (e) => { const left = dirty || jobs > 0; void flush(); if (left) e.preventDefault(); });
addEventListener("dragover", (e) => { e.preventDefault(); document.body.classList.add("is-over"); });
addEventListener("dragleave", (e) => { if (!e.relatedTarget) document.body.classList.remove("is-over"); });
addEventListener("drop", (e) => { e.preventDefault(); document.body.classList.remove("is-over"); void pickFile(e.dataTransfer?.files[0]); });
addEventListener("keydown", (e) => {
  if (!(e.metaKey || e.ctrlKey) || e.key.toLowerCase() !== "z" || $("work").hidden || (e.target as Element).closest?.("input, textarea")) return;
  e.preventDefault();
  if (e.shiftKey) back(redo, undo); else back(undo, redo);
});
matchMedia("(min-width: 1500px)").addEventListener("change", () => { if (!$("work").hidden) drawView(); });
// 狭い画面では、紙面だけを上に残して、下の欄を送れるようにする
new ResizeObserver(() => { const v = document.querySelector<HTMLElement>(".view")!; v.style.setProperty("--skip", `${-$("stages").offsetTop}px`); }).observe($("bar"));
drawHome();
