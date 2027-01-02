// ヘッダーフッターの欄。デフォルトのものを決め、セクションごとに、継承するか、個別に作るか、付けないかを選ぶ。
import { barsOf, frameFor, modeOf, readBar, type Bars, type Mode } from "../src/bands.ts";
import { labelFor, looksOf, places } from "../src/sections.ts";
import { LINE_NAMES } from "../src/parts.ts";
import { rowsIn } from "../src/guess.ts";
import { sidesOf } from "../src/read.ts";
import type { Edge } from "../masugrid/src/xlsx.ts";
import { color, field, h, select, stepper, toggle } from "./dom.ts";
import { button, head, link, part, type Desk } from "./panels.ts";

const PLACES = [["left", "左"], ["center", "中央"], ["right", "右"]] as const;
const nameOf = (d: Desk, name: string) => ({ cover: "表紙", revisions: "変更履歴", toc: "目次" })[name] ?? labelFor(name, places(d.text), looksOf(d.plan)[name]);

/** 印刷するときに、用紙の余白に入る文字。bars がなければ、読むだけ */
const words = (d: Desk, bars: Bars, fixed = false) => part(h("h3", {}, "印刷する文字"), h("p", { className: "hint" }, fixed ? "様式の Excel に設定されている文字です。変えるときは、セクションごとに「個別」にしてください" : "印刷するときに、用紙の上と下の余白に出力します。{{title}} のような変数のほか、ページ番号の {{page}} と、総ページ数の {{pages}} が使えます"),
  ([["header", "ヘッダー"], ["footer", "フッター"]] as const).map(([bar, name]) => h("div", { className: "trio", role: "group", "aria-label": name }, h("span", { className: "label" }, name),
    PLACES.map(([at, where]) => h("label", {}, h("small", {}, where), h("input", { value: bars[bar][at], readOnly: fixed, "aria-label": `${name}の${where}`, oninput: (e: Event) => { bars[bar][at] = (e.target as HTMLInputElement).value; d.changed(); } }))))));

/** デフォルトのヘッダーフッター */
export function band(d: Desk): HTMLElement[] {
  const { form, plan } = d, on = plan.body >= 0, rows = form.sheets[plan.body]?.rowPx.length ?? 0;
  const others = [...new Set(["cover", ...(plan.look.history.use ? ["revisions"] : []), ...(plan.look.toc.use ? ["toc"] : []), ...places(d.text).map((p) => p.name).filter((n) => n !== "toc" && n !== "revisions")])].filter((n) => (n === "cover" ? plan.cover >= 0 : true));
  const apart = others.filter((n) => modeOf(plan, n) !== "default").map((n) => nameOf(d, n));
  return [
    head("ヘッダーフッター", "デフォルトのヘッダーフッターです。継承しているセクションにも、同じものが出ます"),
    apart.length > 0 && part(h("p", { className: "hint" }, `継承していないセクション: ${apart.join("、")}`)),
    part(h("h3", {}, "枠"), h("p", { className: "hint" }, "文書名や文書番号の欄を、各ページの上部のセルに出力します"),
      plan.base ? h("div", { className: "row" }, h("span", { className: "label" }, "枠を付ける"), toggle("枠を付ける", on, (v) => d.pageOn("frame", v)))
        : !on && h("p", { className: "hint" }, "左の「元の様式」から、枠に使うシートを選んでください"),
      on && (plan.base ? stepper("高さ（行）", plan.frame, [1, 15], (v) => { plan.frame = v; d.changed(); }) : stepper("高さ（行）", plan.frame, [0, Math.min(40, rows - 1)], (v) => { plan.frame = v; if (plan.more) d.changed(); else d.again(); }))),
    words(d, plan.bars ?? barsOf(form, plan), !plan.bars),
  ].filter((x) => x !== false);
}

const SIDES = [["none", "なし"], ["rows", "左右"], ["box", "左右と下"]] as const;
/** 本文を囲む線。枠のシートごとに決める */
export function sides(d: Desk, sheet: number): HTMLElement {
  const { form, plan } = d, now = plan.sides?.[sheet] ?? sidesOf(form.sheets[sheet]!, rowsIn(form, plan, sheet)), t = plan.look.table;
  const edge: Edge = now.left ?? now.right ?? now.bottom ?? { line: "thin", color: t.lineColor }, kind = !now.left && !now.right && !now.bottom ? "none" : now.left && now.right ? (now.bottom ? "box" : "rows") : "own";
  const set = (k: string, e: Edge) => {
    const only = (x: Edge | undefined) => (x ? e : undefined);
    (plan.sides ??= {})[sheet] = k === "none" ? {} : k === "own" ? { left: only(now.left), right: only(now.right), bottom: only(now.bottom) } : { left: e, right: e, ...(k === "box" && { bottom: e }) };
    d.changed(true);
  };
  return part(h("h3", {}, "本文の枠線"),
    field("線を引く所", select([...SIDES.map(([v, n]): [string, string] => [v, n]), ...(kind === "own" ? [["own", "いまのまま"] as [string, string]] : [])], kind, (v) => set(v, edge), { className: "half" }), true),
    kind !== "none" && [field("線の種類", select(LINE_NAMES, edge.line, (v) => set(kind, { ...edge, line: v as Edge["line"] }), { className: "half" }), true), color("線の色", edge.color, (v) => { plan.sides = { ...plan.sides, [sheet]: Object.fromEntries(Object.entries(now).filter(([, x]) => x).map(([k, x]) => [k, { ...x!, color: v }])) }; d.changed(); })]);
}

const NOTES: Record<Mode, string> = {
  default: "デフォルトのヘッダーフッターと同じものが出ます。デフォルトを変えると、ここも変わります",
  own: "このセクションだけのヘッダーフッターです。初めの形は、デフォルトの写しです",
  none: "このセクションには、何も付けません",
};
/** セクションのヘッダーフッター */
export function bandFor(d: Desk, name: string): HTMLElement[] {
  const { form, plan } = d, cover = name === "cover", mode = modeOf(plan, name), b = plan.bands?.[name], f = frameFor(plan, name);
  const raw = cover && !b ? form.sheets[plan.cover] : undefined, given = raw && [raw.header, raw.footer].some((x) => Object.values(readBar(x)).some(Boolean)); // 様式の表紙に、もとから付いているもの
  const pick = h("div", { className: "modes", role: "group", "aria-label": "ヘッダーフッターの種類" }, ([["default", "継承"], ["own", "個別"], ["none", "なし"]] as const).map(([m, label]) =>
    h("button", { type: "button", "aria-pressed": String(mode === m && !given), "data-hold": `mode/${m}`, onclick: () => d.band(name, m) }, h("strong", {}, label))));
  return [
    head("ヘッダーフッター", `「${nameOf(d, name)}」のセクションに付けるものです`),
    part(pick, h("p", { className: "hint later" }, given ? "いまは、様式の表紙に設定されている文字を、そのまま印刷します" : NOTES[mode]),
      mode === "default" && h("div", { className: "row tight" }, button("デフォルトを編集", () => d.choose("frame")))),
    mode === "own" && !cover && part(h("h3", {}, "枠"), h("p", { className: "hint" }, "各ページの上部のセルに出力します。キャンバスで、パーツを動かしたり、追加したりできます"),
      (plan.base || plan.body >= 0) && h("div", { className: "row" }, h("span", { className: "label" }, "枠を付ける"), toggle("枠を付ける", Boolean(f), (v) => d.bandFrame(name, v))),
      f && stepper("高さ（行）", b!.frame!, [plan.base ? 1 : 0, plan.base ? 15 : Math.min(40, form.sheets[f.sheet]!.rowPx.length - 1)], (v) => { b!.frame = v; d.changed(); })),
    mode === "own" && !cover && f !== undefined && sides(d, f.sheet),
    mode === "own" && cover && part(h("p", { className: "hint" }, "枠のような欄は、表紙にパーツを置いて作れます")),
    mode === "own" && words(d, b!.bars!),
    part(link(d, cover ? "cover" : name === "toc" ? "toc" : name === "revisions" ? "history" : `section:${name}`, `「${nameOf(d, name)}」の設定に戻る`)),
  ].filter((x) => x !== false);
}
/** セクションの欄に出す、いまのヘッダーフッターと、直す所への入り口 */
export function bandRow(d: Desk, name?: string): HTMLElement {
  const mode = name === undefined ? undefined : modeOf(d.plan, name);
  return part(h("h3", {}, "ヘッダーフッター"), h("ul", { className: "places is-design" }, h("li", {}, h("button", { type: "button", "data-hold": "band", onclick: () => d.choose(name === undefined ? "frame" : `bars:${name}`) }, name === undefined ? "編集" : "種類",
    mode && h("em", { className: mode === "own" ? "is-own" : "" }, { default: "継承", own: "個別", none: "なし" }[mode])))));
}
