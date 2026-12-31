// 画面の部品を作る小さな関数。
type Props = Record<string, unknown>;
type Child = Node | string | false | undefined | null | Child[];

export function h<K extends keyof HTMLElementTagNameMap>(tag: K, props: Props = {}, ...kids: Child[]): HTMLElementTagNameMap[K] {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (v === undefined || v === false) continue;
    if (k.startsWith("on")) el.addEventListener(k.slice(2), v as EventListener);
    else if (k in el && !k.includes("-") && k !== "list" && k !== "style") (el as unknown as Props)[k] = v;
    else el.setAttribute(k, String(v));
  }
  add(el, kids);
  return el;
}
function add(el: Node, kids: Child[]): void {
  for (const k of kids) {
    if (Array.isArray(k)) add(el, k);
    else if (k) el.appendChild(typeof k === "string" ? document.createTextNode(k) : k);
  }
}

let serial = 0;
/** 見出し付きの入力欄 */
export const field = (label: string, input: HTMLElement, side = false): HTMLElement => {
  input.id ||= `f${++serial}`;
  return h("div", { className: side ? "row" : "field" }, h("label", { htmlFor: input.id }, label), input);
};
export const check = (label: string, on: boolean, change: (on: boolean) => void): HTMLElement =>
  field(label, h("input", { type: "checkbox", checked: on, onchange: (e: Event) => change((e.target as HTMLInputElement).checked) }), true);
export const select = (options: [string, string][], value: string, change: (v: string) => void, props: Props = {}): HTMLSelectElement => {
  const el = h("select", { ...props, onchange: () => change(el.value) }, options.map(([v, label]) => h("option", { value: v }, label)));
  el.value = value;
  return el;
};
export function stepper(label: string, value: number, range: [number, number] | (() => [number, number]), change: (v: number) => void, by = 1): HTMLElement {
  let now = value;
  const out = h("output", {}, String(value));
  const move = (d: number) => () => { const [min, max] = typeof range === "function" ? range() : range, next = Math.min(max, Math.max(min, now + d)); if (next !== now) { now = next; out.textContent = String(now); change(now); } };
  return h("div", { className: "row", role: "group", "aria-label": label }, h("label", {}, label),
    h("span", { className: "step" }, h("button", { type: "button", "aria-label": `${label}を減らす`, onclick: move(-by) }, "−"), out, h("button", { type: "button", "aria-label": `${label}を増やす`, onclick: move(by) }, "+")));
}
export const color = (label: string, value: string, change: (v: string) => void): HTMLElement =>
  field(label, h("input", { type: "color", value: `#${value.toLowerCase()}`, onchange: (e: Event) => change((e.target as HTMLInputElement).value.slice(1).toUpperCase()) }), true);
/** 並んだ中から1つを選ぶボタン */
export function seg<T>(label: string, list: readonly (readonly [string, T])[], value: T, change: (v: T) => void): HTMLElement {
  const buttons = list.map(([name, v]) => h("button", { type: "button", "aria-pressed": String(v === value), onclick: () => { buttons.forEach((b, i) => b.setAttribute("aria-pressed", String(list[i]![1] === v))); change(v); } }, name));
  return h("span", { className: "seg", role: "group", "aria-label": label }, buttons);
}
/** 見出しの横に、選ぶボタンを置いた行 */
export const segRow = <T>(label: string, list: readonly (readonly [string, T])[], value: T, change: (v: T) => void): HTMLElement => h("div", { className: "row" }, h("label", {}, label), seg(label, list, value, change));
/** なしにもできる色 */
export function maybeColor(label: string, value: string | null, change: (v: string | null) => void): HTMLElement {
  const row = color(label, value ?? "DDEBF7", change);
  const input = row.querySelector("input")!;
  input.disabled = !value;
  const id = `f${++serial}`;
  row.insertBefore(h("input", { type: "checkbox", id, checked: Boolean(value), "aria-label": `${label}を付ける`, onchange: (e: Event) => { const on = (e.target as HTMLInputElement).checked; input.disabled = !on; change(on ? input.value.slice(1).toUpperCase() : null); } }), input);
  return row;
}
