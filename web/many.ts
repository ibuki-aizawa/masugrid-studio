// パーツをそろえる操作と、2つ以上を選んでいるときの右の欄。
import { align, unitsIn, type Align, type Axis } from "../src/arrange.ts";
import { snapper, type Part, type TextPart } from "../src/parts.ts";
import { color, h, icon, maybeColor, stepper, type Icon } from "./dom.ts";
import { button, head, part, type Desk } from "./panels.ts";

const HOWS: [Align, Icon, string][] = [["left", "alignLeft", "左揃え"], ["center", "alignCenter", "左右の中央揃え"], ["right", "alignRight", "右揃え"], ["top", "alignTop", "上揃え"], ["middle", "alignMiddle", "上下の中央揃え"], ["bottom", "alignBottom", "下揃え"]];
const GAPS: [Axis, Icon, string][] = [["x", "spreadX", "左右に等間隔で並べる"], ["y", "spreadY", "上下に等間隔で並べる"]];

/** 整列のボタン。1つだけ選んでいるときは、ページに合わせる */
export function alignRow(d: Desk, list: readonly Part[]): HTMLElement {
  const n = unitsIn(list), one = n < 2, set = (ic: Icon, name: string, go: () => void, off = false) => h("button", { type: "button", title: name, "aria-label": name, disabled: off, "data-hold": `align/${ic}`, onclick: go }, icon(ic));
  return h("div", { className: "aligns", role: "group", "aria-label": one ? "ページに合わせて整列" : "整列" },
    HOWS.map(([how, ic, name]) => set(ic, one ? `${name}（ページに合わせる）` : name, () => { const ps = d.take(), g = d.ground(ps[0]!.sheet); align(ps, how, g, snapper(g.sheet)); d.changed(true); })),
    !one && GAPS.map(([axis, ic, name]) => set(ic, n < 3 ? `${name}（3つ以上選ぶと使えます）` : name, () => d.spread(axis), n < 3)));
}

/** 2つ以上を選んでいるときの欄 */
export function many(d: Desk, list: readonly Part[]): HTMLElement[] {
  const groups = new Set(list.map((p) => p.group)), same = groups.size === 1 && !groups.has(undefined);
  const texts = list.filter((p): p is TextPart => p.kind === "text" && !p.paint), words = texts.filter((p) => p.text.trim()), lifted = list.some((p) => !d.plan.parts.includes(p));
  const all = (change: (p: TextPart) => void) => { for (const p of d.take()) if (p.kind === "text" && !p.paint) change(p); d.changed(lifted); };
  return [
    h("div", { className: "head" }, [...head(same ? "グループ" : `${list.length} 個を選択中`, same ? `${list.length} 個のパーツを、まとめて動かせます。中の1つを直すときは、もう一度クリックします` : undefined).childNodes],
      h("div", { className: "row tight" }, same ? button("グループ解除", () => d.group(false)) : button("グループ化", () => d.group(true)), button("複製", () => d.copy()), button("最前面へ移動", () => d.stack("front")), button("最背面へ移動", () => d.stack("back")), button("削除", () => d.removeAll()))),
    part(h("h3", {}, "整列"), alignRow(d, list)),
    texts.length > 0 && part(h("h3", {}, "まとめて変更"),
      words.length > 0 && [
        stepper("テキストのサイズ", words[0]!.font.size ?? 11, [6, 60], (v) => all((p) => { if (p.text.trim()) p.font.size = v; })),
        color("テキストの色", words[0]!.font.color ?? "000000", (v) => all((p) => { if (p.text.trim()) p.font.color = v; })),
      ],
      maybeColor("塗り", texts[0]!.fill, (v) => all((p) => { p.fill = v; }))),
  ].filter((x) => x !== false);
}
