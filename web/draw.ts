// 紙面を描く。セルは Masugrid のページと同じ描き方にし、テキストボックスを重ねる。
import type { TemplateSheet } from "../masugrid/src/index.ts";
import { drawSheet } from "../masugrid/web/preview.ts";
import type { FormSheet, Shape } from "../src/read.ts";
import { h } from "./dom.ts";

export const sum = (px: number[]) => px.reduce((a, b) => a + b, 0);

export function paper(s: TemplateSheet | FormSheet): HTMLElement {
  const el = drawSheet(s);
  if ("shapes" in s) for (const x of s.shapes) el.append(shape(x));
  return el;
}
function shape(x: Shape): HTMLElement {
  const el = h("div", { className: "shape" }, x.text && h("span", {}, x.text));
  Object.assign(el.style, {
    left: `${x.x}px`, top: `${x.y}px`, width: `${Math.max(1, x.width)}px`, height: `${Math.max(1, x.height)}px`, padding: x.text ? "" : "0",
    background: x.fill ? `#${x.fill}` : "", border: x.line ? `${Math.max(1, x.line.width)}px solid #${x.line.color}` : "",
    alignItems: x.v === "top" ? "start" : x.v === "center" ? "center" : "end", textAlign: x.h === "general" ? "left" : x.h,
    fontFamily: `"${x.font.name ?? ""}", "Hiragino Sans", "Noto Sans CJK JP", sans-serif`, fontSize: `${(x.font.size ?? 11) * 4 / 3}px`, fontWeight: x.font.bold ? "700" : "", color: `#${x.font.color ?? "000000"}`,
    borderRadius: x.plain ? "" : "8px",
  });
  return el;
}

/** 紙面を、置き場所の幅に合わせて縮めて置く。zoom は、幅いっぱいを 1 とした倍率 */
export function stage(el: HTMLElement, width: number, height: number, zoom: number, label: string): HTMLElement {
  const inner = h("div", { className: "zoom" }, el);
  const box = h("div", { className: "stage", tabIndex: 0, role: "group", "aria-label": label }, inner);
  const fit = () => {
    const room = box.clientWidth - parseFloat(getComputedStyle(box).paddingLeft) * 2;
    if (room <= 0) return;
    const k = Math.min(1, room / width) * zoom;
    el.style.transform = `scale(${k})`;
    inner.style.width = `${width * k}px`;
    inner.style.height = `${height * k}px`;
  };
  new ResizeObserver(fit).observe(box);
  return box;
}
