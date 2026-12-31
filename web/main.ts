// 画面。決めごと(Plan)を直すたびに、テーマ一式を作り直し、見本の原稿を Masugrid で変換して見せる。
import "../masugrid/web/zod.ts"; // いちばん先に読み込む
import { zipSync, strToU8 } from "fflate";
import { convert, SpecError, type TemplateSheet } from "../masugrid/src/index.ts";
import { xlsxName } from "../masugrid/web/filename.ts";
import { readSheets } from "../masugrid/web/preview.ts";
import { build, placeholders, TEMPLATE, type Kit } from "../src/build.ts";
import { blocks, guess, guessLeft, guessTexts, items, type Item, type Plan } from "../src/guess.ts";
import { exampleOf, KEYS, labelOf, used } from "../src/keys.ts";
import { readForm, starts, type Form, type FormSheet, type Range } from "../src/read.ts";
import { guessLook, headingLook, rowAt, tableLook, type Column } from "../src/style.ts";
import { check, color, field, h, maybeColor, select, stepper } from "./dom.ts";
import { paper, stage, sum } from "./draw.ts";
import { save } from "./save.ts";
import example from "../examples/form.xlsx";

const $ = (id: string) => document.getElementById(id)!;
const STEPS = ["差し込み", "見出しと表", "見比べる", "書き出す"];
type Pick = "h1" | "h2" | "h3" | "table";

let form: Form, plan: Plan;
let step = 0, sheet = 0, shown = 0, after = true, zoom = 1;
let now: string | undefined; // 選んでいる項目
let pick: Pick | undefined; // 様式から見た目を選んでいる途中
let manual: Record<string, string | null> = {}; // 画面で直した差し込み。見当を付け直しても残す。null は元の文字のまま
let own: string | undefined; // 直した見本の原稿
let result: { kit: Kit; xlsx: Uint8Array; sheets: TemplateSheet[]; warnings: string[] } | undefined;
let error = "";

// ---- 様式を開く

async function open(name: string, data: Uint8Array): Promise<void> {
  try {
    const next = readForm(data);
    if (!next.sheets.some((s) => s.cells.size || s.shapes.length)) throw new SpecError("文字の入ったシートがありません");
    form = next;
    plan = guess(form, name);
  } catch (e) {
    if (!(e instanceof SpecError)) console.error(e);
    $("file").textContent = `${name} を開けません。${e instanceof SpecError ? e.message : "パスワードの付いた Excel や、古い .xls ではないか確かめてください"}`;
    return;
  }
  $("file").textContent = data === SAMPLE ? "見本の様式（架空の会社）を開いています" : `${name}.xlsx を開いています`;
  manual = {}; own = now = pick = result = undefined; step = 0; shown = 0; after = true;
  sheet = Math.max(0, plan.cover >= 0 ? plan.cover : plan.body);
  draw();
  await make();
}
const SAMPLE = example as unknown as Uint8Array;

async function pickFile(file: File | undefined): Promise<void> {
  if (!file) return;
  if (!/\.xls[xm]$/i.test(file.name)) { $("file").textContent = `${file.name} は開けません。.xlsx を選んでください`; return; }
  await open(file.name.replace(/\.xls[xm]$/i, ""), new Uint8Array(await file.arrayBuffer()));
}

// ---- 作り直す

let timer = 0, turn = 0;
/** 直したあとに呼ぶ。続けて直している間は待つ */
function changed(redraw = false): void {
  if (redraw) draw();
  clearTimeout(timer);
  timer = setTimeout(() => void make(), 250) as unknown as number;
}
async function make(): Promise<void> {
  const mine = ++turn;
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
    if (mine !== turn) return;
    result = { kit, xlsx, sheets: readSheets(xlsx), warnings };
    error = "";
  } catch (e) {
    if (mine !== turn) return;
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
  tabs($("steps"), STEPS.map((label, i) => ({ label: `${i + 1} ${label}` })), step, (i) => {
    if (i === 1 && step !== 1) shown = Math.max(0, (result?.sheets ?? []).findIndex((x) => ![plan.cover >= 0 && result?.sheets[0]?.name, plan.look.history.label, plan.look.toc.label].includes(x.name))); // 見出しと表は、本文を見ながら直す
    else if (i !== step) shown = 0;
    step = i; pick = undefined; draw();
  });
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

function drawView(): void {
  const stages = $("stages"), bar = $("bar"), old = stages.querySelector(".stage");
  const [top, left] = [old?.scrollTop ?? 0, old?.scrollLeft ?? 0];
  bar.className = pick ? "bar is-picking" : "bar";
  const say = (text: string) => h("p", {}, text);
  const size = h("span", { className: "seg", role: "group", "aria-label": "表示の大きさ" }, ([["全体", 1], ["中", 1.7], ["大", 2.8]] as const).map(([label, z]) =>
    h("button", { type: "button", "aria-pressed": String(zoom === z), onclick: () => { zoom = z; drawView(); } }, label)));
  let views: { title?: string; el: HTMLElement }[] = [];

  if (step === 0 || pick) {
    tabs($("tabs"), form.sheets.map((s, i) => ({ label: s.name, note: role(i) })), sheet, (i) => { sheet = i; now = undefined; draw(); });
    views = [{ el: original(sheet) }];
    bar.replaceChildren(...(pick
      ? [say(pick === "table" ? "表の見出しの行を、1マス押してください" : `見出し${pick[1]}の手本にする文字を押してください`), h("button", { type: "button", className: "button", onclick: () => { pick = undefined; draw(); } }, "やめる")]
      : [say(role(sheet) ? "点線のマスを押すと、差し込む項目を選べます" : "このシートは雛形に入りません。見た目の手本としてだけ使います"), size]));
  } else if (step === 2) {
    const list = pairs();
    shown = Math.min(shown, Math.max(0, list.length - 1));
    tabs($("tabs"), list, shown, (i) => { shown = i; drawView(); });
    const p = list[shown];
    const wide = matchMedia("(min-width: 1500px)").matches;
    const both = p && [{ title: "元の様式", el: original(p.before) }, { title: "できた Excel", el: made(p.after) }];
    views = !both ? [] : wide ? both : [both[after ? 1 : 0]!];
    bar.replaceChildren(wide || !p ? say("左が元の様式、右ができた Excel") : h("span", { className: "seg", role: "group", "aria-label": "見比べる" }, ["元の様式", "できた Excel"].map((label, i) =>
      h("button", { type: "button", "aria-pressed": String(after === (i === 1)), onclick: () => { after = i === 1; drawView(); } }, label))), size);
  } else {
    const list = result?.sheets ?? [];
    shown = Math.min(shown, Math.max(0, list.length - 1));
    tabs($("tabs"), list.map((s) => ({ label: s.name })), shown, (i) => { shown = i; drawView(); });
    views = list[shown] ? [{ el: made(shown) }] : [];
    bar.replaceChildren(say("見本の原稿を、作ったテーマで変換した Excel"), size);
  }
  stages.className = views.length > 1 ? "stages is-pair" : "stages";
  stages.replaceChildren(...(views.length ? views.map(({ title, el }) => h("figure", {}, title && views.length > 1 && h("figcaption", {}, title), el)) : [h("p", { className: error ? "wait error" : "wait" }, error || "作っています")]));
  const box = stages.querySelector(".stage");
  if (box) { box.scrollTop = top; box.scrollLeft = left; }
}

function made(i: number): HTMLElement {
  const s = result!.sheets[i]!;
  return stage(paper(s), sum(s.colPx), sum(s.rowPx), zoom, `できた Excel の「${s.name}」`);
}

/** 元の様式。差し込みの段階では、選べるマスと枠の範囲を重ねる */
function original(i: number): HTMLElement {
  const s = form.sheets[i]!, el = paper(s);
  const xs = starts(s.colPx), ys = starts(s.rowPx);
  const area = (r: Range) => ({ left: xs[r.col]!, top: ys[r.row]!, width: xs[r.col + r.cols]! - xs[r.col]!, height: ys[r.row + r.rows]! - ys[r.row]! });
  const spot = (box: { left: number; top: number; width: number; height: number }, name: string, className: string, act: () => void, ...kids: (Node | false)[]) => {
    const b = h("button", { type: "button", className: `spot ${className}`, "aria-label": name, onclick: act }, ...kids);
    Object.assign(b.style, { left: `${box.left}px`, top: `${box.top}px`, width: `${box.width}px`, height: `${box.height}px` });
    el.append(b);
  };
  if (pick) {
    for (const b of blocks(s)) if (b.text.trim()) spot(area(b.range), b.text, "", () => take(s, b.range));
  } else if (step === 0) {
    if (i === plan.body) guides(el, s, xs, ys);
    for (const item of items(form, plan, i)) {
      const text = plan.texts[item.id], keys = used(text ?? item.text);
      const x = item.shape === undefined ? area(item.range!) : { left: s.shapes[item.shape]!.x, top: s.shapes[item.shape]!.y, width: s.shapes[item.shape]!.width, height: s.shapes[item.shape]!.height };
      spot(x, `${item.text || "空のマス"}${keys.length ? `。差し込み: ${keys.map(labelOf).join("、")}` : ""}`, `${keys.length || text !== undefined ? "is-set" : ""} ${item.id === now ? "is-now" : ""}`, () => choose(item.id),
        keys.length > 0 && h("b", {}, keys.map(labelOf).join("・")));
    }
  }
  return stage(el, xs.at(-1)!, ys.at(-1)!, zoom, `元の様式の「${s.name}」`);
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
  if (id && matchMedia("(max-width: 960px)").matches) $("side").scrollIntoView({ block: "nearest", behavior: "smooth" });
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
  side.replaceChildren(...[inserts, looks, compare, output][step]!());
  for (const d of side.querySelectorAll("details")) if (open.includes(d.dataset.name)) d.open = true;
  drawError();
}
const part = (...kids: Parameters<typeof h>[2][]): HTMLElement => h("div", {}, ...kids);
const fold = (name: string, title: string, note: string | undefined, ...kids: Parameters<typeof h>[2][]): HTMLElement =>
  h("details", { "data-name": name }, h("summary", {}, h("span", {}, title, note && h("span", { className: "found" }, ` ${note}`))), ...kids);

/** 1 差し込み */
function inserts(): HTMLElement[] {
  const s = form.sheets[sheet]!;
  const all = items(form, plan, sheet);
  const item = all.find((i) => i.id === now);
  if (item) return [editor(item)];

  const roles = select([["cover", "表紙"], ["body", "ページ枠（毎ページの上に付く部分）"], ["", "雛形に入れない"]], sheet === plan.cover ? "cover" : sheet === plan.body ? "body" : "", (v) => {
    if (plan.cover === sheet) plan.cover = -1;
    if (plan.body === sheet) { plan.body = -1; plan.frame = 0; }
    if (v === "cover") plan.cover = sheet;
    if (v === "body") { plan.body = sheet; plan.frame = s.titleRows || Math.min(3, s.rowPx.length); plan.left = guessLeft(s, plan.frame); plan.right = 1; }
    plan.look = { ...guessLook(form, plan.cover, plan.body, plan.frame) };
    again();
  });
  const out = [part(field(`「${s.name}」の使い方`, roles),
    sheet === plan.body && [
      stepper("枠の行数", plan.frame, [0, Math.min(40, s.rowPx.length - 1)], (v) => { plan.frame = v; again(); }),
      stepper("本文の左の空き", plan.left, [0, 20], (v) => { plan.left = v; changed(); drawView(); }),
      stepper("本文の右の空き", plan.right, [0, 20], (v) => { plan.right = v; changed(); drawView(); }),
    ])];
  if (role(sheet)) {
    const set = all.filter((i) => plan.texts[i.id] !== undefined || used(i.text).length), rest = all.filter((i) => !set.includes(i) && i.text);
    const line = (i: Item) => h("li", {}, h("button", { type: "button", onclick: () => choose(i.id) }, h("span", {}, i.text.replace(/\s+/g, " ") || "空のマス"), h("em", {}, used(plan.texts[i.id] ?? i.text).map(labelOf).join("・") || (plan.texts[i.id] !== undefined ? "書き換え" : ""))));
    out.push(part(h("h2", {}, `差し込むところ ${set.length} か所`), set.length ? h("ul", { className: "list" }, set.map(line)) : h("p", { className: "hint" }, "紙面のマスを押して、差し込む項目を選んでください")));
    if (rest.length) out.push(fold("rest", "そのまま残す文字", `${rest.length} か所`, h("ul", { className: "list" }, rest.map(line))));
  }
  const keys = [...new Set(["title", ...placeholders(form, plan)])];
  out.push(part(h("h2", {}, "見本に入れる値"), h("p", { className: "hint" }, "実際の文書では、Markdown の先頭（front matter）に書く項目です"), h("div", { className: "values" }, keys.flatMap((k) => [
    h("label", { htmlFor: `v-${k}` }, labelOf(k), h("small", {}, k)),
    h("input", { id: `v-${k}`, value: plan.samples[k] || exampleOf(k), oninput: (e: Event) => { plan.samples[k] = (e.target as HTMLInputElement).value; changed(); } }),
  ]))));
  return out;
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
  const input = h("textarea", { value: text, rows: Math.min(6, text.split("\n").length + 1), oninput: () => { set(input.value); drawView(); changed(); } });
  const chips = KEYS.map(({ key, label }) => h("button", {
    type: "button", "aria-pressed": String(used(text).includes(key)),
    onclick: () => { if (item.text.trim() && !item.text.includes("\n") && !used(item.text).length) plan.samples[key] ||= item.text.trim(); set(`{{${key}}}`); changed(true); },
  }, label));
  return part(
    h("div", { className: "title" }, h("h2", {}, item.shape === undefined ? "選んだマス" : "選んだテキストボックス"), h("button", { type: "button", className: "link", onclick: () => choose(undefined) }, "一覧に戻る")),
    h("p", { className: "hint" }, item.text ? `元の文字: ${item.text.replace(/\n/g, " / ")}` : "元は空のマスです", item.formula !== undefined && `（数式 =${item.formula}）`),
    h("div", { className: "chips", role: "group", "aria-label": "差し込む項目" }, chips),
    field("入る文字", input),
    h("p", { className: "hint" }, "「第{{version}}版」のように、文字と混ぜて書けます。項目の名前は自由に増やせます"),
    h("div", { className: "row" }, h("button", { type: "button", className: "button", onclick: () => { set(item.text); changed(true); } }, "元の文字に戻す"), h("button", { type: "button", className: "button", onclick: () => { set(""); changed(true); } }, "空にする")),
  );
}

/** 2 見出しと表 */
const LINES: [string, string][] = [["", "なし"], ["hair", "極細"], ["thin", "細い"], ["medium", "中くらい"], ["thick", "太い"], ["double", "二重"], ["dotted", "点線"]];
const FONTS = ["ＭＳ ゴシック", "ＭＳ Ｐゴシック", "ＭＳ 明朝", "ＭＳ Ｐ明朝", "游ゴシック", "游明朝", "メイリオ", "Meiryo UI", "BIZ UDゴシック", "BIZ UDPゴシック"];
const from = (what: Pick) => h("button", { type: "button", className: "button", onclick: () => { pick = what; if (sheet === plan.cover) sheet = Math.max(0, plan.body); draw(); $("bar").scrollIntoView({ block: "nearest" }); } }, "様式から選ぶ");
const seen = (ok: boolean) => (ok ? "様式から読み取り済み" : "様式に見つからず、仮の形");

function looks(): HTMLElement[] {
  const { look } = plan;
  const line = (label: string, value: string | null, change: (v: string) => void, none = true) => field(label, select(none ? LINES : LINES.slice(1), value ?? "", change, { className: "half" }), true);
  return [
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
  ];
}
const FIELDS: [string, string][] = [["no", "通し番号"], ["version", "版"], ["date", "日付"], ["kind", "区分"], ["place", "箇所"], ["description", "内容"], ["reason", "理由"], ["author", "担当"], ["approver", "承認"], ["reviewer", "確認"]];
const STANDARD: Column[] = [["版", "version", 4], ["日付", "date", 5], ["担当", "author", 5], ["改訂内容", "description", 16]].map(([label, field, width]) => ({ label, field, width, align: "left" }) as Column);

function columns(): HTMLElement {
  const { history } = plan.look;
  const list = (history.columns ??= structuredClone(STANDARD));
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

/** 4 書き出す */
function output(): HTMLElement[] {
  const status = h("p", { className: "hint", role: "status" });
  const XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  const base = () => xlsxName(plan.name)?.replace(/\.xlsx$/, "") ?? "theme";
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
    part(h("h2", {}, "使い方"), h("p", { className: "hint" }, "プレイグラウンドで、原稿と一緒に theme.yaml と template.xlsx を選びます。コマンドでは、次のように使います。"),
      h("pre", { className: "code", tabIndex: 0 }, `masugrid spec.md --theme ${/[\s&;|<>()$`"'\\]/.test(base()) ? `"${base()}/theme.yaml"` : `${base()}/theme.yaml`}`),
      plan.look.history.use && h("p", { className: "hint" }, "変更履歴の列を変えたテーマは、npm の 0.2.0 ではまだ使えません。その次の版から使えます。")),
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
addEventListener("dragover", (e) => { e.preventDefault(); document.body.classList.add("is-over"); });
addEventListener("dragleave", (e) => { if (!e.relatedTarget) document.body.classList.remove("is-over"); });
addEventListener("drop", (e) => { e.preventDefault(); document.body.classList.remove("is-over"); void pickFile(e.dataTransfer?.files[0]); });
matchMedia("(min-width: 1500px)").addEventListener("change", () => drawView());
void open("画面設計書", SAMPLE);
