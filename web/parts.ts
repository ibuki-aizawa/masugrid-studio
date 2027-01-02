// 右の欄の、パーツを直すところ。
import { KEYS, labelOf, used } from "../src/keys.ts";
import { clamp, edgeOf, framed, frameOf, FRAMES, LINE_NAMES, type Frame, type ImagePart, type Part, type StampPart, type TextPart } from "../src/parts.ts";
import type { Edge } from "../masugrid/src/xlsx.ts";
import { fold } from "./panels.ts";
import { marks, paintPanel, repeatPanel, sidesRow, turn } from "./rich.ts";
import { check, color, field, h, maybeColor, num, segRow, select, stepper } from "./dom.ts";

export const FONTS = ["ＭＳ ゴシック", "ＭＳ Ｐゴシック", "ＭＳ 明朝", "ＭＳ Ｐ明朝", "游ゴシック", "游明朝", "メイリオ", "Meiryo UI", "BIZ UDゴシック", "BIZ UDPゴシック"];
export interface Ctx {
  step: { x: number; y: number }; width: number; height: number;
  /** 直したあとに呼ぶ。panel を付けると、右の欄も作り直す */
  change(panel?: boolean): void;
  pickImage(p: ImagePart): void;
  /** マス目ペイントを続ける、やめる */
  paint?: { on: boolean; toggle(): void };
}

/** 右の欄の、ひとまとまり */
const group = (title: string, ...kids: Parameters<typeof h>[2][]) => h("div", {}, h("h3", {}, title), ...kids);

/** 位置と大きさ。画像は、縦横の比を保つ */
export function place(p: Part, c: Ctx, aligns?: HTMLElement): HTMLElement {
  const box = h("div", { className: "nums" });
  const draw = (but?: string) => {
    const at = (label: string, name: string, key: "x" | "y" | "width" | "height") => {
      const by = key === "x" || key === "width" ? c.step.x : c.step.y, all = key === "x" || key === "width" ? c.width : c.height;
      const range = (): [number, number] => (key === "x" ? [0, (all - p.width) / by] : key === "y" ? [0, (all - p.height) / by] : [p.kind === "image" ? 0.5 : 1, (all - (key === "width" ? p.x : p.y)) / by]);
      const el = num(label, name, p[key] / by, range, (v) => {
        const ratio = p.width / p.height, next = (p.kind === "image" ? v : Math.round(v)) * by;
        if (Math.abs(next - p[key]) < 0.5) return;
        p[key] = next;
        if (p.kind === "image" && key === "width") p.height = p.width / ratio;
        if (p.kind === "image" && key === "height") p.width = p.height * ratio;
        Object.assign(p, clamp(p, c.width, c.height));
        draw(key);
        c.change();
      });
      el.dataset.key = key;
      return el;
    };
    const next = [at("左", "左端からの位置", "x"), at("上", "上端からの位置", "y"), at("幅", "幅", "width"), at("高さ", "高さ", "height")];
    // 打っている途中の欄は、そのまま残す
    if (but) next.forEach((el) => { if (el.dataset.key !== but) box.querySelector(`[data-key=${el.dataset.key}]`)?.replaceWith(el); });
    else box.replaceChildren(...next);
  };
  draw();
  const even = c.step.x >= 14 && c.step.y >= 14;
  return h("div", {}, h("h3", { className: "with-note" }, "位置とサイズ", h("small", {}, even ? "セル単位" : `${c.step.x} × ${c.step.y} px 単位`)), aligns, box);
}

/** よく使う項目から並べる */
const FIRST = ["title", "subtitle", "document_id", "version", "date", "updated", "author", "approver", "reviewer", "client", "company", "project", "system"];
const rank = (key: string) => (FIRST.indexOf(key) + 100) % 100;
/** 変数を選ぶ欄。same は、いつも同じ文字にするときに呼ぶ */
export function keySelect(text: string, choose: (key: string) => void, same: () => void): HTMLElement {
  const keys = used(text), list = KEYS.filter((k) => k.key !== "sheet" || keys.includes("sheet")).sort((a, b) => rank(a.key) - rank(b.key));
  const own = keys[0] && !list.some((k) => k.key === keys[0]) ? [[keys[0], keys[0]] as [string, string]] : [];
  return field("種類", select([["", "固定のテキスト"], ...own, ...list.map(({ key, label }): [string, string] => [key, `${label}（変数）`])], keys[0] ?? "", (v) => (v ? choose(v) : same())));
}

export function textPanel(p: TextPart, c: Ctx): HTMLElement[] {
  const input = h("textarea", { value: p.text, rows: Math.min(6, p.text.split("\n").length + 1), oninput: () => { p.text = input.value; c.change(); } });
  return [
    h("div", {}, h("h3", {}, "内容"),
      keySelect(p.text, (key) => {
        if (p.label && (!p.label.text || used(p.text).map(labelOf).includes(p.label.text))) p.label.text = labelOf(key);
        p.text = `{{${key}}}`;
        c.change(true);
      }, () => { p.text = used(p.text).map(labelOf).join(" ") || "テキストを入力"; c.change(true); }),
      field("テキスト", input), h("p", { className: "hint" }, "「第{{version}}版」のようにテキストと変数を組み合わせられます。空にすると、四角や線だけになります")),
  ];
}

const opened = (on: boolean, el: HTMLElement) => { if (on) el.setAttribute("open", ""); return el; };
export function style(p: Part, c: Ctx): (HTMLElement | false)[] {
  if (p.kind === "image") return [group("画像", field("代替テキスト", h("input", { value: p.alt, oninput: (e: Event) => { p.alt = (e.target as HTMLInputElement).value; c.change(); } })), h("div", { className: "row" }, h("button", { type: "button", className: "button", onclick: () => c.pickImage(p) }, "画像を変更")))];
  if (p.kind === "stamps") return stamps(p, c);
  if (p.paint) return paintPanel(p, c, () => c.paint?.toggle(), Boolean(c.paint?.on));
  const { font, label } = p, edge = edgeOf(p.border) ?? { line: "thin", color: "000000" };
  const letters = (f: typeof font, name: string, main = false) => [
    stepper(`${name}のサイズ`, f.size ?? 11, [6, 60], (v) => { f.size = v; c.change(); }),
    main ? marks(p, c) : check("太字", Boolean(f.bold), (v) => { f.bold = v || undefined; c.change(); }),
    color(`${name}の色`, f.color ?? "000000", (v) => { f.color = v; c.change(); }),
  ];
  const own = frameOf(p.border);
  const redo = (kind: Frame, e: Edge) => { p.border = kind === "own" ? Object.fromEntries(Object.keys(p.border).map((k) => [k, e])) : framed(kind, e); c.change(true); };
  return [
    Boolean(p.text.trim()) && group("テキスト",
      field("フォント", select([["", "デフォルトと同じ"], ...[...new Set([font.name, ...FONTS])].filter((f) => f !== undefined).map((f): [string, string] => [f, f])], font.name ?? "", (v) => { if (v) font.name = v; else delete font.name; c.change(); })),
      ...letters(font, "テキスト", true),
      turn(p, c),
      segRow("横位置", [["左", "left"], ["中央", "center"], ["右", "right"]] as const, p.h as "left", (v) => { p.h = v; c.change(); }),
      segRow("縦位置", [["上", "top"], ["中央", "center"], ["下", "bottom"]] as const, p.v as "top", (v) => { p.v = v; c.change(); }),
      p.h === "left" && !p.rotation && stepper("インデント", p.indent ?? 0, [0, 10], (v) => { if (v) p.indent = v; else delete p.indent; c.change(); })),
    group("枠と塗り",
      field("枠", select([...FRAMES.map(([v, n]): [string, string] => [v, n]), ...(own === "own" ? [["own", "様式のまま"] as [string, string]] : [])], own, (v) => redo(v as Frame, edge), { className: "half" }), true),
      sidesRow(p, c, edge),
      own !== "none" && [
        field("線の種類", select(LINE_NAMES, edge.line, (v) => redo(own, { ...edge, line: v as Edge["line"] }), { className: "half" }), true),
        color("線の色", edge.color, (v) => redo(own, { ...edge, color: v })),
      ],
      maybeColor("塗り", p.fill, (v) => { p.fill = v; c.change(); })),
    !label && repeatPanel(p, c),
    Boolean(p.text.trim() || label) && !p.repeat && opened(Boolean(label), fold("label", "ラベル", label ? label.text : "なし",
      check("ラベルを表示", Boolean(label), (v) => {
        if (v) p.label = { text: used(p.text).map(labelOf)[0] ?? "ラベル", width: Math.min(c.step.x * (c.step.x === 20 ? 5 : 10), Math.max(c.step.x, p.width - c.step.x * 2)), font: { size: 9, color: "000000" }, fill: "F2F2F2" };
        else delete p.label;
        c.change(true);
      }),
      label && [
        field("ラベルのテキスト", h("input", { value: label.text, oninput: (e: Event) => { label.text = (e.target as HTMLInputElement).value; c.change(); } })),
        stepper(c.step.x === 20 ? "ラベルの幅（セル）" : "ラベルの幅（10px）", Math.round(label.width / c.step.x), () => [1, Math.floor(p.width / c.step.x) - 1], (v) => { label.width = v * c.step.x; c.change(); }),
        ...letters(label.font, "ラベル"), maybeColor("ラベルの塗り", label.fill, (v) => { label.fill = v; c.change(); }),
      ])),
  ];
}

function stamps(p: StampPart, c: Ctx): HTMLElement[] {
  return [group("押印欄",
    h("ul", { className: "names" }, p.names.map((name, i) => h("li", {},
      h("input", { value: name, "aria-label": `${i + 1}つ目の名前`, oninput: (e: Event) => { p.names[i] = (e.target as HTMLInputElement).value; c.change(); } }),
      h("button", { type: "button", "aria-label": `${name}を削除`, disabled: p.names.length < 2, onclick: () => { p.width = Math.round((p.width * (p.names.length - 1)) / p.names.length / c.step.x) * c.step.x; p.names.splice(i, 1); c.change(true); } }, "×")))),
    h("div", { className: "row" }, h("button", { type: "button", className: "button", disabled: p.names.length > 7, onclick: () => {
      const one = p.width / p.names.length;
      p.names.push("確認");
      p.width = Math.round((one * p.names.length) / c.step.x) * c.step.x;
      p.x = Math.max(0, Math.min(p.x, c.width - p.width));
      Object.assign(p, clamp(p, c.width, c.height));
      c.change(true);
    } }, "欄を追加")),
    check("日付欄を表示", p.dated, (v) => { p.dated = v; c.change(); }),
    stepper("名前のサイズ", p.font.size ?? 9, [6, 20], (v) => { p.font.size = v; c.change(); }),
    color("名前の色", p.font.color ?? "000000", (v) => { p.font.color = v; c.change(); }),
    maybeColor("名前の塗り", p.fill, (v) => { p.fill = v; c.change(); }),
    field("線の種類", select(LINE_NAMES, p.edge.line, (v) => { p.edge = { ...p.edge, line: v as Edge["line"] }; c.change(); }, { className: "half" }), true),
    color("線の色", p.edge.color, (v) => { p.edge = { ...p.edge, color: v }; c.change(); }))];
}

/** 画像のファイルを、Excel に入れられる形で読む */
export async function readImage(file: File): Promise<Pick<ImagePart, "data" | "ext" | "width" | "height">> {
  const bitmap = document.createElement("img"), url = URL.createObjectURL(file);
  try {
    bitmap.src = url;
    await bitmap.decode();
    const [width, height] = [bitmap.naturalWidth || 300, bitmap.naturalHeight || 150];
    const ext = ({ "image/png": "png", "image/jpeg": "jpeg" } as Record<string, ImagePart["ext"]>)[file.type];
    if (ext && file.size < 3_000_000) return { data: new Uint8Array(await file.arrayBuffer()), ext, width, height };
    // SVG や WebP は、そのままでは古い Excel で開けないので PNG にする。GIF も、ギャラリーが受け付けないので同じにする
    const k = Math.min(1600 / Math.max(width, height), file.type === "image/svg+xml" ? 8 : 1);
    const canvas = Object.assign(document.createElement("canvas"), { width: Math.round(width * k), height: Math.round(height * k) });
    canvas.getContext("2d")!.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
    const blob = await new Promise<Blob | null>((ok) => canvas.toBlob(ok, "image/png"));
    if (!blob) throw new Error();
    return { data: new Uint8Array(await blob.arrayBuffer()), ext: "png", width, height };
  } finally { URL.revokeObjectURL(url); }
}
