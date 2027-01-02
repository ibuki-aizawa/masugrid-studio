// 左の一覧の、テーマを作るファイル。template.xlsx の中身と、sample.md を見せる。見るだけで、ここでは直さない。
import { strToU8 } from "fflate";
import { TEMPLATE, type Kit } from "../src/build.ts";
import { ownBands } from "../src/bands.ts";
import type { Plan } from "../src/guess.ts";
import { labelOf, used } from "../src/keys.ts";
import { cellText, readForm, type FormSheet } from "../src/read.ts";
import { labelFor, looksOf, places } from "../src/sections.ts";
import { sizeOf } from "./assets.ts";
import { h, icon } from "./dom.ts";
import { button, head, part, XLSX, type Desk } from "./panels.ts";
import { save } from "./save.ts";

const read = new WeakMap<Kit, FormSheet[]>();
/** エクスポートする template.xlsx を、読み直したもの。変数の目印も、入ったままにする */
export function rawSheets(kit: Kit): FormSheet[] {
  let s = read.get(kit);
  if (!s) read.set(kit, s = readForm(kit.template).sheets);
  return s;
}
/** そのシートを何に使うか。build で入れる順と同じに数える */
export function rolesOf(plan: Plan, text: string): string[] {
  const spots = places(text), looks = looksOf(plan);
  const out = [plan.cover >= 0 && "表紙", plan.body >= 0 && "ヘッダーフッター", ...ownBands(plan).filter(([, b]) => b.sheet !== undefined).map(([n]) => `${labelFor(n, spots, looks[n])}のヘッダーフッター`)].filter((x) => x !== false);
  return out.length ? out : ["使わない空のシート"];
}
/** テーマと一緒に渡す見本。仕様書の中身は、テーマには入れない */
export const sampleOf = (d: Pick<Desk, "doc" | "own" | "result">): string => (d.doc ? undefined : d.own) ?? d.result!.kit.sample;

const close = (d: Desk, name: string) => h("button", { type: "button", className: "icon", "aria-label": `${name}を閉じる`, title: "閉じる", onclick: () => d.close() }, icon("close"));
function export_(name: string, data: () => [Uint8Array | string, string]): HTMLElement[] {
  const told = h("p", { className: "hint", role: "status" });
  return [h("div", { className: "row tight" }, button(`${name} をエクスポート`, () => void save(name, ...data()).then(() => { told.textContent = `${name} をエクスポートしました`; }, () => { told.textContent = "保存しませんでした"; }))), told];
}

export function template(d: Desk): HTMLElement[] {
  const kit = d.result?.kit, top = head("Excel テンプレート", "エクスポートする template.xlsx の中身です。{{title}} などの変数には、変換するときに値が入ります。編集は、左の一覧の表紙やヘッダーフッターで行います", close(d, "Excel テンプレート"));
  if (!kit) return [top, part(h("p", { className: "error" }, "変換エラーがあるので、まだ作成できません。エラーを直すと表示されます"))];
  const roles = rolesOf(d.plan, d.text), sheets = rawSheets(kit), bare = d.plan.cover < 0 && d.plan.body < 0;
  return [top,
    part(h("h3", {}, "シート"), h("ul", { className: "sheets" }, sheets.map((s, i) => {
      const keys = [...new Set([...s.cells.values()].flatMap((c) => used(cellText(c.value))))].filter((k) => k !== "body");
      return h("li", {}, h("button", { type: "button", onclick: () => d.showRaw(i) }, icon("grid"), h("span", {}, h("strong", {}, s.name), h("small", {}, [roles[i] !== s.name && roles[i], keys.length > 0 && `変数: ${keys.map(labelOf).join("、")}`].filter(Boolean).join("・") || "変数なし"))));
    })),
      bare && h("p", { className: "hint" }, "表紙もヘッダーフッターの枠もないので、空のシートが1枚だけ入ります。")),
    part(h("h3", {}, "ファイル"), h("p", { className: "hint" }, `template.xlsx・${sizeOf(kit.template.length)}`), ...export_(TEMPLATE, () => [kit.template, XLSX])),
  ];
}

export function sample(d: Desk): HTMLElement[] {
  const top = head("サンプル原稿", d.doc ? "テーマに同封する sample.md です。この仕様書の内容は入りません" : "テーマに同封する sample.md です。いまの原稿が、そのまま入ります", close(d, "サンプル原稿"));
  if (!d.result) return [top, part(h("p", { className: "error" }, "変換エラーがあるので、まだ作成できません。エラーを直すと表示されます"))];
  const md = sampleOf(d);
  return [top,
    part(!d.doc && h("div", { className: "row tight first" }, button("原稿を編集", () => d.toText())), h("p", { className: "hint" }, `sample.md・${sizeOf(strToU8(md).length)}`), ...export_("sample.md", () => [md, "text/markdown"])),
    part(h("h3", {}, "内容"), h("pre", { className: "code", tabIndex: 0 }, md))];
}
