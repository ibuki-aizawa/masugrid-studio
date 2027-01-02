// アセットの欄。原稿の画像を並べ、使っているかを見せて、挿入、差し替え、削除をする。
import { items } from "../src/guess.ts";
import { nameOf, placed } from "../src/manuscript.ts";
import { partName } from "./compose.ts";
import { h, icon } from "./dom.ts";
import { button, head, part, type Desk } from "./panels.ts";

const TYPES: Record<string, string> = { svg: "image/svg+xml", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp", avif: "image/avif", bmp: "image/bmp" };
const extOf = (name: string) => /\.([^.]+)$/.exec(name)?.[1]?.toLowerCase() ?? "";
export const sizeOf = (bytes: number): string => (bytes < 1000 ? `${bytes} B` : bytes < 999_500 ? `${Math.round(bytes / 1000)} KB` : `${(bytes / 1_000_000).toFixed(1)} MB`);

/** 一度作った小さな画像。欄を作り直しても、ちらつかないように使い回す */
const shown = new Map<Uint8Array, HTMLImageElement>();
let asking: string | undefined; // 削除してよいかを聞いている画像
let jumped: { name: string; at: number } | undefined; // 何か所かで使っている画像を、順に見せるため

function thumb(data: Uint8Array, type: string): { el: HTMLElement; size: HTMLElement } {
  let img = shown.get(data);
  if (!img) {
    img = h("img", { alt: "", decoding: "async", draggable: false });
    img.src = URL.createObjectURL(new Blob([data as BlobPart], { type }));
    shown.set(data, img);
  }
  const size = h("span", {}), tell = () => { if (img.naturalWidth) size.textContent = `${img.naturalWidth}×${img.naturalHeight}・`; };
  if (img.complete) tell(); else img.addEventListener("load", tell, { once: true });
  return { el: h("span", { className: "thumb-box" }, img), size };
}

export function assets(d: Desk): HTMLElement[] {
  const uses = new Map<string, number[]>(), former = new Set(d.former === undefined ? [] : placed(d.former).map((p) => nameOf(p.path)));
  for (const { path, line } of placed(d.text)) { const n = nameOf(path); uses.set(n, [...uses.get(n) ?? [], line]); }
  const names = Object.keys(d.images).sort((a, b) => (uses.get(a)?.[0] ?? Infinity) - (uses.get(b)?.[0] ?? Infinity) || a.localeCompare(b, "ja", { numeric: true }));
  const missing = [...uses.keys()].filter((n) => !d.images[n]), spare = names.filter((n) => !uses.has(n) && !former.has(n));
  if (asking !== undefined && !d.images[asking]) asking = undefined;

  const again = (hold: string) => { d.changedView(); document.querySelector<HTMLElement>(`#side [data-hold="${CSS.escape(hold)}"]`)?.focus({ preventScroll: true }); };
  const act = (what: string, name: string, go: () => void, className = "", title?: string) => h("button", { type: "button", title, className: `button ${className}`, "data-hold": `${what}/${name}`, "aria-label": `${name}${what === "キャンセル" ? " の削除を" : what.includes("を") ? " の" : " を"}${what}`, onclick: go }, what);
  const where = (name: string, lines: number[]) => h("button", { type: "button", className: "link", "data-hold": `use/${name}`, title: "原稿の、使っている場所を表示", onclick: () => {
    const at = jumped?.name === name ? (jumped.at + 1) % lines.length : 0;
    jumped = { name, at };
    d.toLine(lines[at]!);
  } }, lines.length > 1 ? `原稿の ${lines.length} か所で使用中` : "原稿で使用中");

  const row = (name: string) => {
    const data = d.images[name]!, lines = uses.get(name), { el, size } = thumb(data, TYPES[extOf(name)] ?? "image/png");
    const sure = () => { if (lines || former.has(name)) { asking = name; again(`キャンセル/${name}`); } else drop([name]); };
    return h("li", {}, el, h("div", {}, h("strong", { title: name }, name), h("small", {}, size, sizeOf(data.length)), lines ? where(name, lines) : h("small", {}, former.has(name) ? "前の原稿で使用" : "未使用")),
      asking === name
        ? h("div", { className: "ask", role: "group", "aria-label": `${name} を削除` }, h("p", {}, lines ? `原稿の ${lines.length} か所で使っています。削除すると、その場所は枠だけになります。` : "「前の原稿に戻す」で戻る原稿で使っています。"),
          h("div", { className: "row tight" }, act("削除", name, () => drop([name]), "danger"), act("キャンセル", name, () => { asking = undefined; again(`削除/${name}`); })))
        : h("div", { className: "row tight" }, act("挿入", name, () => d.insertPicture(name), "", "原稿のカーソルの位置に挿入"), act("差し替え", name, () => d.swapPicture(name)), act("削除", name, sure)));
  };
  const drop = (list: string[]) => { asking = undefined; d.dropPictures(list); document.querySelector<HTMLElement>("#side [data-hold=add]")?.focus({ preventScroll: true }); };

  // 表紙とページ枠に置いた画像。直すのは、選んだときの欄で
  const fixed = [...new Set([d.plan.cover, d.plan.body])].filter((s) => s >= 0).flatMap((sheet) => {
    const place = sheet === d.plan.cover ? "表紙" : "ページ枠";
    return [...d.plan.parts.flatMap((p) => (p.kind === "image" && p.sheet === sheet ? [{ id: p.id, data: p.data, ext: p.ext as string, name: partName(p), place }] : [])),
      ...(d.plan.base ? [] : items(d.form, d.plan, sheet).flatMap((i) => { const p = i.picture === undefined ? undefined : d.form.sheets[sheet]!.pictures[i.picture]; return p ? [{ id: i.id, data: p.data, ext: p.ext as string, name: "画像", place }] : []; }))];
  });
  const alive = new Set([...Object.values(d.images), ...fixed.map((f) => f.data)]);
  for (const [data, img] of shown) if (!alive.has(data)) { URL.revokeObjectURL(img.src); shown.delete(data); }

  const total = names.reduce((n, k) => n + d.images[k]!.length, 0);
  const close = h("button", { type: "button", className: "icon", "aria-label": "アセットを閉じる", title: "閉じる", onclick: () => { asking = undefined; d.close(); } }, icon("close"));
  return [
    head("アセット", names.length ? `原稿の画像 ${names.length} 個、合計 ${sizeOf(total)}` : "原稿で使う画像を、ここで管理します", close),
    part(h("div", { className: "row tight first" }, h("button", { type: "button", className: "button", "data-hold": "add", onclick: () => d.addPictures() }, "画像を追加"), spare.length > 1 && button(`未使用の ${spare.length} 個を削除`, () => drop(spare))),
      h("p", { className: "hint later" }, names.length ? "未使用の画像は、ドラフトには残り、Excel には入りません。" : "ここに画像をドロップしても追加できます。原稿に入れるまで、Excel には入りません。"),
      names.length > 0 && h("ul", { className: "assets" }, names.map(row))),
    ...(missing.length ? [part(h("h3", {}, "読み込んでいない画像"), h("p", { className: "hint" }, "原稿に書いてありますが、ファイルがありません。"),
      h("ul", { className: "assets" }, missing.map((n) => h("li", {}, h("span", { className: "thumb-box is-empty" }, icon("image")), h("div", {}, h("strong", { title: n }, n), where(n, uses.get(n)!)), h("div", { className: "row tight" }, act("ファイルを選ぶ", n, () => d.swapPicture(n)))))))] : []),
    ...(fixed.length ? [part(h("h3", {}, "表紙とページ枠の画像"), h("ul", { className: "assets" }, fixed.map((f) => { const { el, size } = thumb(f.data, TYPES[f.ext] ?? "image/png"); return h("li", {}, el, h("div", {}, h("strong", {}, f.name), h("small", {}, size, sizeOf(f.data.length)), h("small", {}, f.place)), h("div", { className: "row tight" }, h("button", { type: "button", className: "button", "aria-label": `${f.place}の${f.name}を選択`, onclick: () => d.choose(f.id) }, "選択"))); })))] : []),
  ];
}
