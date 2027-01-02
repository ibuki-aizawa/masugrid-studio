// キャンバスを描く。セルは Masugrid のページと同じ描き方にし、テキストボックスを重ねる。
import type { TemplateSheet } from "../masugrid/src/index.ts";
import { drawSheet } from "../masugrid/web/preview.ts";
import { pagePx } from "../src/parts.ts";
import { common, sum, type FormSheet, type Shape } from "../src/read.ts";
import { h } from "./dom.ts";

/** 中身が少ないシートも、紙1ページ分の高さで見せる */
export function onPage<T extends TemplateSheet>(s: T): T {
  const step = common(s.rowPx) ?? 20, more = Math.floor((pagePx(s) - sum(s.rowPx)) / step);
  return more > 0 ? { ...s, rowPx: [...s.rowPx, ...Array.from({ length: more }, () => step)] } : s;
}

export function paper(s: TemplateSheet | FormSheet): HTMLElement {
  const el = drawSheet(s);
  Object.assign(el.style, { width: `${sum(s.colPx) + 1}px`, height: `${sum(s.rowPx) + 1}px` }); // 右端と下端の罫線が切れないように
  if ("shapes" in s) for (const x of s.shapes) el.append(shape(x));
  return el;
}
const LINE = { hair: "1px dotted", dotted: "1px dotted", thin: "1px solid", medium: "2px solid", thick: "3px solid", double: "3px double" };
export function shape(x: Shape, font = ""): HTMLElement {
  const el = h("div", { className: "shape" }, x.text && h("span", {}, x.text));
  Object.assign(el.style, {
    left: `${x.x}px`, top: `${x.y}px`, width: `${Math.max(1, x.width)}px`, height: `${Math.max(1, x.height)}px`, padding: x.text ? "" : "0",
    background: x.fill ? `#${x.fill}` : "", border: x.line ? `${Math.max(1, x.line.width)}px solid #${x.line.color}` : "",
    alignItems: x.v === "top" ? "start" : x.v === "center" ? "center" : "end", textAlign: x.h === "general" ? "left" : x.h,
    fontFamily: `"${x.font.name ?? font}", "Hiragino Sans", "Noto Sans CJK JP", sans-serif`, fontSize: `${(x.font.size ?? 11) * 4 / 3}px`, fontWeight: x.font.bold ? "700" : "", color: `#${x.font.color ?? "000000"}`,
    borderRadius: x.plain ? "" : "8px",
  });
  if (x.border) { // パーツはセルになるので、セルと同じように、隣と罫線を重ねる
    Object.assign(el.style, { width: `${x.width + 1}px`, height: `${x.height + 1}px`, padding: x.text ? "0 2px" : "0", lineHeight: "1.25" });
    for (const side of ["left", "top", "right", "bottom"] as const) { const e = x.border[side]; if (e) el.style.setProperty(`border-${side}`, `${LINE[e.line as keyof typeof LINE] ?? "1px solid"} #${e.color}`); }
  }
  const t = el.firstElementChild as HTMLElement | null;
  if (t) Object.assign(t.style, { fontStyle: x.font.italic ? "italic" : "", textDecoration: [x.font.strike && "line-through", x.font.underline && "underline"].filter(Boolean).join(" "), paddingLeft: x.indent ? `${x.indent * 10}px` : "" });
  if (x.rotation === 255) (el.firstElementChild as HTMLElement | null)?.style.setProperty("writing-mode", "vertical-rl");
  return el;
}
