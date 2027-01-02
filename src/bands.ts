// セクションごとのヘッダーフッター。デフォルトのものを継承するか、自分のものを持つか、付けない。
// 枠(各ページの上のセル)は、セクションごとに雛形のシートを1枚ずつ持ち、印刷するときの文字は theme.yaml に書く。
import type { Plan } from "./guess.ts";
import { partId } from "./parts.ts";
import type { Form, FormSheet } from "./read.ts";
import { blankForm, frameParts } from "./scratch.ts";

export type Mode = "default" | "own" | "none";
export type Bar = Record<"left" | "center" | "right", string>;
export type Bars = Record<"header" | "footer", Bar>;
/** sheet と frame は、自分の枠のシートの番号と行数。枠がなければ持たない。継承に変えても、戻したときのために残す */
export interface Band { mode: Mode; bars?: Bars; sheet?: number; frame?: number }

/** 表紙は、何も決めなければ付けない。ほかは継承する */
export const modeOf = (plan: Pick<Plan, "bands">, name: string): Mode => plan.bands?.[name]?.mode ?? (name === "cover" ? "none" : "default");
/** 自分のヘッダーフッターを使っているセクション */
export const ownBands = (plan: Pick<Plan, "bands">): [string, Band][] => Object.entries(plan.bands ?? {}).filter(([, b]) => b.mode === "own");
/** 自分の枠のために足したシート。元の様式ではないので、一覧には出さない */
export const isBandSheet = (plan: Pick<Plan, "bands">, sheet: number): boolean => Object.values(plan.bands ?? {}).some((b) => b.sheet === sheet);
/** そのシートの枠を使っているセクション */
export const bandOf = (plan: Pick<Plan, "bands">, sheet: number): string | undefined => ownBands(plan).find(([, b]) => b.sheet === sheet)?.[0];
/** 選んだセクションに付く枠のシートと行数。なければ undefined */
export function frameFor(plan: Plan, name: string | undefined): { sheet: number; rows: number } | undefined {
  const mode = name === undefined ? "default" : modeOf(plan, name), b = name === undefined ? undefined : plan.bands?.[name];
  if (mode === "own") return b?.sheet === undefined ? undefined : { sheet: b.sheet, rows: b.frame ?? 0 };
  return mode === "default" && plan.body >= 0 ? { sheet: plan.body, rows: plan.frame } : undefined;
}
/** ヘッダーフッターを直す所の id。継承しているなら、デフォルトのもの */
export const bandPick = (plan: Plan, name: string | undefined): string => (name === undefined || modeOf(plan, name) === "default" ? "frame" : `bars:${name}`);

/** パーツやセルを置いたシートの、ヘッダーフッターの id。表紙なら undefined */
export const pickOfSheet = (plan: Plan, sheet: number): string | undefined => { const b = bandOf(plan, sheet); return b !== undefined ? `bars:${b}` : sheet === plan.body ? "frame" : undefined; };

const EMPTY = (): Bar => ({ left: "", center: "", right: "" });
/** Excel のヘッダーとフッターの書き方から、左、中央、右の文字を取り出す。書体や大きさの指定は除く */
export function readBar(raw: string | undefined): Bar {
  const out = EMPTY();
  let at: keyof Bar = "center";
  for (const [t, code] of (raw ?? "").matchAll(/&("[^"]*"|K[0-9A-Fa-f]{6}|\d+ ?|[\s\S])|[^&]+/g)) {
    if (code === undefined) out[at] += t;
    else if (code === "L" || code === "C" || code === "R") at = ({ L: "left", C: "center", R: "right" } as const)[code];
    else if (code === "&") out[at] += "&";
    else if (code === "P") out[at] += "{{page}}";
    else if (code === "N") out[at] += "{{pages}}";
    else if (code === "A") out[at] += "{{sheet}}";
  }
  for (const k of ["left", "center", "right"] as const) out[k] = out[k].trim();
  return out;
}
/** デフォルトの、印刷する文字。様式をインポートしたときは、様式のシートに書いてあるもの */
export function barsOf(form: Form, plan: Plan): Bars {
  const s = form.sheets[plan.body];
  return structuredClone(plan.bars) ?? { header: readBar(s?.header), footer: readBar(s?.footer) };
}

const addSheet = (form: Form, s: FormSheet): Form => ({ sheets: [...form.sheets, s] });
const nameFor = (form: Form, name: string): string => {
  const base = `様式 ${name.replace(/[\\/?*[\]:']/g, "_")}`.slice(0, 28);
  let n = base;
  for (let i = 2; form.sheets.some((s) => s.name === n); i++) n = `${base} ${i}`;
  return n;
};
/** デフォルトの枠を写して、そのセクションのものにする */
export function cloneFrame(form: Form, plan: Plan, name: string, band: Band, from = plan.body, rows = plan.frame): Form {
  const to = form.sheets.length, s = form.sheets[from]!;
  band.sheet = to; band.frame = rows;
  const moved = (id: string) => `${to}/${id.slice(id.indexOf("/") + 1)}`, mine = (id: string) => id.startsWith(`${from}/`);
  for (const [id, t] of Object.entries(plan.texts)) if (mine(id)) plan.texts[moved(id)] = t;
  plan.gone.push(...plan.gone.filter(mine).map(moved));
  if (plan.sides?.[from]) plan.sides[to] = { ...plan.sides[from] };
  plan.parts.push(...plan.parts.filter((p) => p.sheet === from).map((p) => ({ ...structuredClone(p), ...(p.from && { from: moved(p.from) }), id: partId(), sheet: to })));
  return addSheet(form, { ...s, name: nameFor(form, name) });
}
/** 新しい枠を足す。はじめから作ったテーマだけ */
function newFrame(form: Form, plan: Plan, name: string, band: Band): Form {
  const s = form.sheets[0]!, to = form.sheets.length, f = frameParts(plan.look, to, s.colPx.length);
  band.sheet = to; band.frame = f.frame;
  plan.parts.push(...f.parts);
  return addSheet(form, { ...blankForm(s.orientation, s.gridlines).sheets[1]!, name: nameFor(form, name) });
}
/** 継承、個別、なしを切り替える。個別の初めの形は、デフォルトと同じ。シートを足したら、新しい Form を返す */
export function setMode(form: Form, plan: Plan, name: string, mode: Mode): Form {
  const bands = plan.bands ??= {}, band = bands[name] ??= { mode };
  band.mode = mode;
  if (mode !== "own" || band.bars) return form;
  band.bars = barsOf(form, plan);
  return name === "cover" || plan.body < 0 ? form : cloneFrame(form, plan, name, band); // 表紙は、どこにでもパーツを置けるので、枠を持たない
}
/** 個別のヘッダーフッターの、枠の付け外し */
export function setFrame(form: Form, plan: Plan, name: string, on: boolean): Form {
  const band = plan.bands![name]!;
  if (!on) { plan.parts = plan.parts.filter((p) => p.sheet !== band.sheet); delete band.sheet; delete band.frame; return form; }
  return plan.body >= 0 ? cloneFrame(form, plan, name, band) : plan.base ? newFrame(form, plan, name, band) : form;
}
/** セクションをテーマから外したとき */
export function dropBand(plan: Plan, name: string): void {
  const b = plan.bands?.[name];
  if (!b) return;
  plan.parts = plan.parts.filter((p) => p.sheet !== b.sheet);
  delete plan.bands![name];
}
/** 別のテーマに替えたとき。個別のものは、文字を残し、枠は新しいテーマのものを写し直す */
export function carryBands(form: Form, plan: Plan, from: Plan["bands"]): Form {
  for (const [name, b] of Object.entries(from ?? {})) {
    if (plan.bands?.[name]) continue;
    (plan.bands ??= {})[name] = { mode: b.mode, ...(b.bars && { bars: structuredClone(b.bars) }) };
    if (b.bars && b.sheet !== undefined && name !== "cover") form = setFrame(form, plan, name, true);
  }
  return form;
}
/** 表紙にも、デフォルトの枠を付けるときの、表紙のパーツ。枠のパーツを、表紙のシートの上に写す */
export function onCover(plan: Plan): Plan {
  if (!plan.base || plan.cover < 0 || plan.body < 0 || modeOf(plan, "cover") !== "default") return plan;
  return { ...plan, parts: [...plan.parts.filter((p) => p.sheet === plan.body).map((p) => ({ ...p, id: `${p.id}@cover`, sheet: plan.cover })), ...plan.parts] };
}
