// セクションの欄。追加する種類の一覧と、選んだセクションの見た目と場所。
import { addSection, dropSection, labelFor, looksOf, moveSection, places, presetOf, PRESETS, type Place, type Preset, type SectionColumn, type SectionLook } from "../src/sections.ts";
import { check, field, h, icon, maybeColor, seg, select, stepper } from "./dom.ts";
import { button, head, link, part, type Desk } from "./panels.ts";

const pageName = (p: Place, n: number) => p.head?.text || `${n + 1}ページ目`;
const own = { title: "", name: "", table: true };

/** セクションを追加する欄 */
export function adding(d: Desk): HTMLElement[] {
  const list = places(d.text), looks = looksOf(d.plan), used = (n: string) => list.filter((p) => p.name === n).length;
  const others = Object.keys(looks).filter((n) => !presetOf(n) && n !== "toc" && n !== "revisions");
  const put = (p: Omit<Preset, "note" | "look" | "label"> & { title: string }, look: SectionLook) => {
    looks[p.name] ??= structuredClone(look);
    const last = list.filter((x) => x.name === p.name).at(-1), made = addSection(d.text, p, last);
    d.edit(made.md, `「${p.title}」を原稿に追加しました`, { name: p.name, at: last ? used(p.name) : 0, line: made.line });
  };
  const item = (name: string, label: string, note: string, columns: string[] | undefined, go: () => void) => h("li", {}, h("button", { type: "button", className: "kind", "data-hold": `kind/${name}`, onclick: go },
    h("span", { className: "kind-look", "aria-hidden": "true" }, columns ? h("span", { className: "kind-row" }, columns.slice(0, 5).map((c) => h("i", {}, c))) : h("span", { className: "kind-text" }), columns && h("span", { className: "kind-row is-blank" }, columns.slice(0, 5).map(() => h("i", {})))),
    h("span", { className: "kind-name" }, h("strong", {}, label), used(name) > 0 && h("em", {}, `${used(name)} ページ使用中`)), h("small", {}, note)));
  const title = h("input", { value: own.title, placeholder: "例: 帳票定義", "data-hold": "own-title", oninput: () => { own.title = title.value; } }), name = h("input", { value: own.name, placeholder: "例: report", autocapitalize: "off", spellcheck: false, "data-hold": "own-name", oninput: () => { own.name = name.value; } });
  const wrong = h("p", { className: "hint is-wrong", role: "alert" });
  return [
    head("セクションを追加", "原稿にページを1つ追加します。見た目は、セクションごとに設定できます", h("button", { type: "button", className: "icon", "aria-label": "閉じる", onclick: () => d.close() }, icon("close"))),
    part(h("h3", {}, "種類を選ぶ"), h("ul", { className: "kinds" },
      PRESETS.map((p) => item(p.name, p.label, p.note, p.columns, () => put({ ...p, title: used(p.name) ? `${p.label} ${used(p.name) + 1}` : p.label }, p.look))),
      others.map((n) => { const label = labelFor(n, list, looks[n]), columns = list.find((p) => p.name === n)?.columns ?? looks[n]!.columns?.map((c) => c.label); return item(n, label, "このテーマのセクション", columns?.length ? columns : undefined, () => put({ name: n, title: used(n) ? `${label} ${used(n) + 1}` : label, ...(columns?.length && { columns }) }, {})); }))),
    part(h("h3", {}, "自分で作る"), field("ページの題", title), field("セクション名（class）", name), h("p", { className: "hint" }, "テーマの設定は、この名前ごとに保存されます。日本語も使えます"),
      h("div", { className: "row" }, h("span", { className: "label" }, "最初の内容"), seg("最初の内容", [["表", true], ["文章", false]] as const, own.table, (v) => { own.table = v; d.changedView(); })), wrong,
      h("div", { className: "row tight" }, button("追加", () => {
        const t = title.value.trim(), n = name.value.trim() || t.replace(/\s+/g, "-");
        if (!t) { wrong.textContent = "ページの題を書いてください"; title.focus(); return; }
        if (/[\s"'<>=&]/.test(n)) { wrong.textContent = "セクション名に、空白と記号（\" ' < > = &）は使えません"; name.focus(); return; }
        if (n === "toc" || n === "revisions") { wrong.textContent = `${n} は、${n === "toc" ? "目次" : "変更履歴"}に使う名前です。ほかの名前にしてください`; name.focus(); return; }
        Object.assign(own, { title: "", name: "" });
        put({ name: n, title: t, ...(own.table && { columns: ["No.", "項目", "内容"] }) }, own.table ? { columns: [{ label: "No.", width: 3, align: "center" }, { label: "項目", width: 8 }, { label: "内容" }] } : {});
      }, "primary"))),
  ];
}

/** 選んだセクションの欄 */
export function section(d: Desk, name: string): HTMLElement[] {
  const list = places(d.text), mine = list.filter((p) => p.name === name), looks = looksOf(d.plan), look = looks[name] ?? structuredClone(presetOf(name)?.look ?? {}), label = labelFor(name, list, look);
  const at = Math.min(d.place, mine.length - 1), here = mine[at];
  const set = (over: Partial<SectionLook>, redraw = false) => { Object.assign(look, over); for (const k of Object.keys(look) as (keyof SectionLook)[]) if (look[k] === undefined) delete look[k]; looks[name] = look; d.changed(redraw); };
  const code = h("code", {}, `<section class="${name}">`);
  const top = h("div", { className: "head" }, h("div", { className: "title" }, h("h2", {}, mine.length > 1 ? label : here?.head?.text ?? label)), h("p", { className: "hint" }, code, mine.length > 1 ? ` を ${mine.length} ページで使っています。見た目の設定は、すべてに反映されます` : mine.length ? " のページです" : " は、原稿でまだ使っていません"));
  const labels = here?.columns.length ? here.columns : mine.find((p) => p.columns.length)?.columns ?? look.columns?.map((c) => c.label) ?? [];
  const column = (l: string): SectionColumn => look.columns?.find((c) => c.label === l) ?? { label: l };
  const fix = (l: string, over: Partial<SectionColumn>) => { const columns = labels.map((x) => { const c = { ...column(x), ...(x === l && over) }; if (c.width === undefined) delete c.width; if (c.align === undefined) delete c.align; return c; }); set({ columns }); };
  const theme = d.plan.look.table, fill = look.table?.headFill as string | null | undefined, text = look.table?.headColor as string | undefined;
  const paint = (over: Record<string, unknown>) => set({ table: { ...look.table, ...over } });
  const move = (by: -1 | 1) => { const next = here && moveSection(d.text, here, by); if (next) d.edit(next.md, undefined, { name, at: places(next.md).filter((p) => p.name === name).findIndex((p) => p.from === next.line), line: next.line }); };
  const more = () => {
    const p = presetOf(name), from = here ?? mine.at(-1), made = addSection(d.text, { name, title: `${p?.label ?? label} ${mine.length + 1}`, ...(labels.length && { columns: labels }), ...(p?.lead && { lead: p.lead }), ...(p?.front && { front: true }) }, from);
    d.edit(made.md, "同じ形のページを追加しました", { name, at: from ? mine.indexOf(from) + 1 : 0, line: made.line });
  };
  return [
    top,
    mine.length > 1 && part(h("h3", {}, "ページ"), h("ul", { className: "places" }, mine.map((p, i) => h("li", {}, h("button", { type: "button", "aria-current": i === at ? "true" : undefined, "data-hold": `place/${i}`, onclick: () => d.choosePlace(name, i) }, pageName(p, i)))))),
    here ? part(h("h3", {}, mine.length > 1 ? "選んだページ" : "内容"), h("button", { type: "button", className: "link", onclick: () => d.toLine(here.from) }, "原稿のこの場所を編集"),
      h("div", { className: "row tight" }, h("button", { type: "button", className: "button", "data-hold": "up", disabled: !moveSection(d.text, here, -1), onclick: () => move(-1) }, "前へ移動"), h("button", { type: "button", className: "button", "data-hold": "down", disabled: !moveSection(d.text, here, 1), onclick: () => move(1) }, "後ろへ移動")))
      : part(h("div", { className: "row" }, button("原稿に追加", more, "primary"))),
    part(h("h3", {}, "見出し"), check("見出しに番号を付ける", look.numbering ?? true, (v) => set({ numbering: v ? undefined : false })), check("目次に載せる", look.toc ?? true, (v) => set({ toc: v ? undefined : false }))),
    labels.length > 0 && part(h("h3", {}, "表の列"), h("p", { className: "hint" }, "列は原稿の表から読み取ります。幅はセルの数で、空欄なら自動です"),
      h("ul", { className: "columns is-section" }, labels.map((l) => {
        const c = column(l);
        return h("li", {}, h("span", { title: l }, l.replace(/<br\s*\/?>/gi, "") || "（空）"),
          h("input", { type: "number", inputMode: "numeric", min: 1, max: 60, placeholder: "自動", value: c.width === undefined ? "" : String(c.width), "aria-label": `「${l}」の幅`, oninput: (e: Event) => { const s = (e.target as HTMLInputElement).value, v = Math.round(Number(s)); if (!s) fix(l, { width: undefined }); else if (v >= 1 && v <= 60) fix(l, { width: v }); } }),
          select([["left", "左"], ["center", "中央"], ["right", "右"]], c.align ?? "left", (v) => fix(l, { align: v as SectionColumn["align"] }), { "aria-label": `「${l}」の揃え` }));
      })), stepper("行数（空行を含む）", look.rows ?? 0, [0, 100], (v) => set({ rows: v || undefined }))),
    labels.length > 0 && part(h("h3", {}, "表の色"), check("このセクションだけ変える", fill !== undefined || text !== undefined, (v) => { if (v) paint({ headFill: theme.headFill ?? "FFF2CC", headColor: theme.headColor }); else set({ table: undefined }, true); if (v) d.changedView(); }),
      ...(fill !== undefined || text !== undefined ? [maybeColor("見出し行の塗り", fill ?? null, (v) => paint({ headFill: v })), h("div", {}, maybeColor("見出し行のテキスト", text ?? theme.headColor, (v) => paint({ headColor: v ?? theme.headColor })))] : []), link(d, "table", "すべての表のスタイルを編集")),
    part(h("div", { className: "row tight" }, here && button("同じ形のページを追加", more), here && button(mine.length > 1 ? "このページを削除" : "原稿から削除", () => d.edit(dropSection(d.text, here), `「${pageName(here, at)}」を原稿から削除しました`, mine.length > 1 ? { name, at: Math.max(0, at - 1) } : undefined)),
      !here && button("テーマから削除", () => { delete looks[name]; d.choose(undefined); d.changed(true); }))),
  ].filter((x) => x instanceof HTMLElement);
}
