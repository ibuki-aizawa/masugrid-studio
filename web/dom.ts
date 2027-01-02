// 画面のパーツを作る小さな関数。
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
  row.insertBefore(h("input", { type: "checkbox", id, checked: Boolean(value), "aria-label": `${label}を有効にする`, onchange: (e: Event) => { const on = (e.target as HTMLInputElement).checked; input.disabled = !on; change(on ? input.value.slice(1).toUpperCase() : null); } }), input);
  return row;
}

/** 名前を中に書いた、小さな数の欄。範囲は、値を入れるたびに数え直す */
export function num(label: string, name: string, value: number, range: () => [number, number], change: (v: number) => void, by = 1): HTMLElement {
  const show = (v: number) => String(Math.round(v * 10) / 10);
  const el = h("input", {
    type: "number", inputMode: "decimal", step: by, value: show(value), "aria-label": name,
    oninput: () => { const v = Number(el.value), [min, max] = range(); if (el.value.trim() && Number.isFinite(v) && v >= min && v <= max) change(v); },
    onchange: () => { const [min, max] = range(), v = Math.min(max, Math.max(min, Number(el.value) || min)); el.value = show(v); change(v); },
  });
  return h("label", { className: "num", title: name }, h("span", { "aria-hidden": "true" }, label), el);
}
/** 付けるか付けないかの切り替え */
export const toggle = (name: string, on: boolean, change: (on: boolean) => void): HTMLElement =>
  h("button", { type: "button", role: "switch", className: "switch", "aria-checked": String(on), "aria-label": name, title: on ? `${name}（オン）` : `${name}（オフ）`, onclick: () => change(!on) }, h("i", {}));

const ICONS = {
  select: "M4 2.5l8.5 7-4 .6-2 3.9z", text: "M3 4V3h10v1M8 3v10M6 13h4", key: "M5.5 3C4 3 4.500 5 4 6.500 3.700 7.500 2.500 8 2.500 8s1.200.5 1.500 1.500C4.500 11 4 13 5.500 13M10.500 3c1.500 0 1 2 1.500 3.500.3 1 1.500 1.500 1.500 1.500s-1.200.5-1.500 1.500C11.500 11 12 13 10.500 13",
  image: "M2.500 3.500h11v9h-11zM2.500 11l3.500-3.500 3 3 1.500-1.500 3 2.500M10.300 6.200h.01", stamps: "M2 3.500h12v9H2zM6 3.500v9M10 3.500v9M2 6.500h12", box: "M3 3.500h10v9H3z", line: "M2.500 8h11", upright: "M8 2.500v11",
  paint: "M3 3.500h10v9H3zM6.300 3.500v9M9.700 3.500v9M3 6.500h10M3 9.500h10M6.300 6.500h3.400v3H6.300z",
  undo: "M6 3L2.500 6.500 6 10M2.500 6.500H10a3.500 3.500 0 010 7H7", redo: "M10 3l3.500 3.500L10 10M13.500 6.500H6a3.500 3.500 0 000 7h3", fit: "M2.500 6V2.500H6M10 2.500h3.500V6M13.500 10v3.500H10M6 13.500H2.500V10", close: "M4 4l8 8M12 4l-8 8", menu: "M4 6.500L8 10.500l4-4",
  list: "M2.500 4h11M5 8h8.500M5 12h8.500", add: "M8 3v10M3 8h10", tune: "M2.500 5h6M12 5h1.500M10 3.300v3.400M2.500 11H4M7.500 11h6M5.700 9.300v3.400",
  page: "M4 2.500h5.500L12.500 5.500v8h-8.500zM9.500 2.500v3h3", head: "M3.500 3v10M10.500 3v10M3.500 8h7", grid: "M2.500 3h11v10h-11zM2.500 6.300h11M2.500 9.700h11M7 3v10", code: "M5.500 4.500L2 8l3.500 3.500M10.500 4.500L14 8l-3.500 3.500", whole: "M8 2.500a5.500 5.500 0 100 11 5.500 5.500 0 000-11zM8 2.500v11M8 5h4.600M8 8h5.500M8 11h4.600", back: "M10 3L5 8l5 5",
  flow: "M5.5 2.500h5v3h-5zM2 10.500h4.500v3H2zM9.500 10.500H14v3H9.500zM8 5.500v2.500M4.200 10.500V8h7.600v2.500",
  fold: "M6 4l4 4-4 4",
  alignLeft: "M2.500 2.500v11M5 4h8.500v2.700H5zM5 9.300h5V12H5z", alignCenter: "M8 2.500V4M8 6.700v2.600M8 12v1.500M3.500 4h9v2.700h-9zM5.500 9.300h5V12h-5z", alignRight: "M13.500 2.500v11M2.500 4H11v2.700H2.500zM6 9.300h5V12H6z",
  alignTop: "M2.500 2.500h11M4 5h2.700v8.500H4zM9.300 5H12v5H9.300z", alignMiddle: "M2.500 8H4M6.700 8h2.600M12 8h1.500M4 3.500h2.700v9H4zM9.300 5.500H12v5H9.300z", alignBottom: "M2.500 13.500h11M4 2.500h2.700V11H4zM9.300 6H12v5H9.300z",
  spreadX: "M2.500 2.500v11M13.500 2.500v11M6.500 4.500h3v7h-3z", spreadY: "M2.500 2.500h11M2.500 13.500h11M4.500 6.500h7v3h-7z",
} as const;
export type Icon = keyof typeof ICONS;
export function icon(name: Icon): SVGElement {
  const ns = "http://www.w3.org/2000/svg", svg = document.createElementNS(ns, "svg"), path = document.createElementNS(ns, "path");
  for (const [k, v] of Object.entries({ viewBox: "0 0 16 16", width: "16", height: "16", fill: "none", stroke: "currentColor", "stroke-width": "1.3", "stroke-linecap": "round", "stroke-linejoin": "round", "aria-hidden": "true" })) svg.setAttribute(k, v);
  path.setAttribute("d", ICONS[name]);
  svg.append(path);
  return svg;
}
