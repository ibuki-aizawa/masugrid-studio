// 原稿の欄。素の textarea の下に、同じ文字を色分けして重ねる。上にツールと文書情報、下に表の操作と注意を置く。
import { labelOf } from "../src/keys.ts";
import { editTable, enter, front, fromTsv, inBody, insert, kinds, prefix, setFront, setTitle, tableAt, titleOf, type Edit, type Kind, type TableStep } from "../src/manuscript.ts";
import { isTag, places, revisionsOf, setRevisions } from "../src/sections.ts";
import { h, icon, type Icon } from "./dom.ts";

export interface Info {
  /** 文書情報に出す変数 */
  keys: string[];
  /** 変更履歴の列。出力しないテーマでは undefined */
  columns: { label: string; field: string }[] | undefined;
}
export interface On {
  /** 本文か文書情報を直した。alone は、続けて打っている途中ではない直し */
  input(text: string, alone: boolean): void;
  /** カーソルのある行が変わった */
  caret(line: number): void;
  undo(redo: boolean): void;
  images(files: File[]): void;
  pickImages(): void;
  openFile(): void;
  openAssets(): void;
  openSections(): void;
  info(): Info;
}
export interface Note { text: string; line?: number; act?: [string, () => void] }
export interface Writer {
  readonly text: string;
  readonly line: number;
  /** 画面の外で変わった原稿に合わせる。変わった所にカーソルを置く */
  /** 原稿を入れ替える。top を付けると、別の原稿として先頭から見せる */
  set(text: string, top?: boolean): void;
  /** その行を見える所に出して、少しの間だけ目立たせる。focus を付けると、そこから書ける */
  go(line: number, focus?: boolean): void;
  /** カーソルの所に、画像などの段落を差し込む */
  put(block: string): void;
  notes(list: Note[]): void;
  /** 文書情報の欄を、いまの原稿に合わせる */
  info(): void;
  openInfo(on: boolean): void;
  can(undo: boolean, redo: boolean): void;
  /** アセットの数と、その欄を出しているか */
  assets(count: number, open: boolean): void;
}

const INLINE = /(`[^`\n]+`|!?\[[^\]\n]*\]\([^)\n]*\)|\*\*[^*\n]+\*\*)/;
function paint(line: string, kind: Kind): Node[] {
  if (!line) return [document.createTextNode("\u200b")];
  if (kind === "front") { const m = /^(\s*(?:- )?[\w.-]+:)(.*)$/.exec(line); return m ? [h("b", {}, m[1]!), document.createTextNode(m[2]!)] : [document.createTextNode(line)]; }
  if (kind === "code" || kind === "comment" || kind === "heading") return [document.createTextNode(line)];
  const mark = kind === "" ? /^\s*(?:[-*+]|\d+[.)])(?=\s)/.exec(line)?.[0] ?? "" : "";
  return [...(mark ? [h("b", {}, mark)] : []), ...line.slice(mark.length).split(INLINE).flatMap((s, i): Node[] => (!s ? [] : i % 2 ? [h("i", {}, s)] : [document.createTextNode(s)]))];
}

const TABLE = "| 項目 | 内容 |\n| ---- | ---- |\n|      |      |";
const DIAGRAM = "```mermaid\nflowchart LR\n  A[申請] --> B{承認}\n  B -->|はい| C[登録]\n  B -->|いいえ| A\n```";

export function writer(root: HTMLElement, on: On): Writer {
  const back = h("div", { className: "md-back", "aria-hidden": "true" });
  const area = h("textarea", { id: "md", spellcheck: false, autocapitalize: "off", autocomplete: "off", "aria-label": "原稿（Markdown）", placeholder: "# 見出し\n\nここに Markdown で書きます" });
  const scroll = h("div", { className: "md-scroll" }, h("div", { className: "md-page" }, back, area));
  const bar = h("div", { className: "md-bar", role: "toolbar", "aria-label": "原稿のツール" }), form = h("div", { className: "md-info", id: "md-info", hidden: true }), foot = h("div", { className: "md-foot" });
  root.replaceChildren(bar, form, scroll, foot);

  let lines: string[] = [], kind: Kind[] = [], band: string[] = [], line = -1, composing = false, list: Note[] = [];
  // ---- 色分け。変わった行だけを描き直す
  function draw(): void {
    const next = area.value.split("\n"), how = kinds(next), wrap = next.map(() => "");
    for (const p of places(area.value)) for (let i = p.from; i <= p.to; i++) wrap[i] = `in-section${i === p.from ? " is-first" : i === p.to ? " is-end" : ""}`;
    next.forEach((l, i) => { if (how[i] !== "code" && isTag(l)) wrap[i] += " is-tag"; });
    let a = 0, b = 0;
    while (a < next.length && a < lines.length && next[a] === lines[a] && how[a] === kind[a] && wrap[a] === band[a]) a++;
    while (b < next.length - a && b < lines.length - a && next[next.length - 1 - b] === lines[lines.length - 1 - b] && how[how.length - 1 - b] === kind[kind.length - 1 - b] && wrap[wrap.length - 1 - b] === band[band.length - 1 - b]) b++;
    for (let i = lines.length - b - 1; i >= a; i--) back.children[i]!.remove();
    const fresh = document.createDocumentFragment();
    for (let i = a; i < next.length - b; i++) fresh.append(h("div", { className: [how[i] && `is-${how[i]}`, wrap[i]].filter(Boolean).join(" ") }, ...paint(next[i]!, how[i]!)));
    back.insertBefore(fresh, back.children[a] ?? null);
    lines = next; kind = how; band = wrap;
  }
  const lineAt = (pos: number) => { let n = 0; for (let i = area.value.indexOf("\n"); i >= 0 && i < pos; i = area.value.indexOf("\n", i + 1)) n++; return n; };
  const startOf = (n: number) => lines.slice(0, n).reduce((a, l) => a + l.length + 1, 0);
  function see(n: number, middle = false): void {
    const el = back.children[n] as HTMLElement | undefined;
    if (!el) return;
    const top = el.offsetTop, high = scroll.clientHeight;
    if (top < scroll.scrollTop + 8 || top + Math.min(el.offsetHeight, high) > scroll.scrollTop + high - 8) scroll.scrollTop = Math.max(0, top - high * (middle ? 0.35 : 0.5));
  }
  function caret(): void {
    const now = lineAt(area.selectionStart);
    if (now !== line) { back.children[line]?.classList.remove("is-at"); line = now; if (document.activeElement === area) on.caret(now); }
    back.children[now]?.classList.toggle("is-at", document.activeElement === area);
    drawFoot();
  }
  /** 直した文字を入れて、カーソルを置く */
  function apply(e: Edit | undefined, from = e?.at): void {
    if (!e) return;
    area.value = e.text;
    area.setSelectionRange(from!, e.at);
    draw(); caret(); see(line);
    on.input(e.text, true);
  }
  const add = (block: string) => { area.focus({ preventScroll: true }); apply(insert(area.value, inBody(area.value, area.selectionStart), block)); };

  // ---- ツール
  const tool = (name: string, ic: Icon | string, go: () => void, over: Record<string, unknown> = {}) => h("button", { type: "button", title: name, "aria-label": name, onmousedown: (e: Event) => e.preventDefault(), onclick: go, ...over }, ic.length > 2 ? icon(ic as Icon) : h("span", { "aria-hidden": "true" }, ic));
  const wrap = () => {
    const [a, b] = [area.selectionStart, area.selectionEnd], said = area.value.slice(a, b), on = /^\*\*[^]*\*\*$/.test(said), next = on ? said.slice(2, -2) : `**${said || "太字"}**`;
    area.focus({ preventScroll: true });
    apply({ text: area.value.slice(0, a) + next + area.value.slice(b), at: a + next.length - (said || on ? 0 : 2) }, said ? a : a + 2);
  };
  const mark = (what: "heading" | "bullet" | "number") => () => { area.focus({ preventScroll: true }); const e = prefix(area.value, area.selectionStart, area.selectionEnd, what); apply(e, e.from); };
  const info = h("button", { type: "button", className: "md-open", "aria-expanded": "false", "aria-controls": "md-info", onclick: () => self.openInfo(Boolean(form.hidden)) }, "文書情報");
  const undo = tool("元に戻す", "undo", () => on.undo(false), { className: "md-undo" }), redo = tool("やり直す", "redo", () => on.undo(true), { className: "md-undo" });
  const assets = h("button", { type: "button", className: "md-open", "aria-pressed": "false", title: "原稿の画像を、一覧で確認する", onclick: () => on.openAssets() }, "アセット");
  bar.append(info, h("span", { className: "md-tools" },
    tool("見出し（押すたびに深くなります）", "H", mark("heading")), tool("太字（Ctrl か ⌘ と B）", "B", wrap), tool("箇条書き", "list", mark("bullet")), tool("番号付きリスト", "1.", mark("number")),
    tool("表を追加", "grid", () => add(TABLE)), tool("Mermaid の図を追加", "flow", () => add(DIAGRAM)), tool("画像を追加", "image", () => on.pickImages()), tool("セクションを追加", "page", () => on.openSections()), undo, redo),
    assets, h("button", { type: "button", className: "md-open md-file", onclick: () => on.openFile() }, ".md を開く"));

  // ---- 下の欄。表の中では表の操作、ほかでは注意と文字数
  let footed = "";
  const STEPS: [TableStep, string][] = [["rowAdd", "行を追加"], ["rowDrop", "行を削除"], ["colAdd", "列を追加"], ["colDrop", "列を削除"], ["tidy", "整える"]];
  function drawFoot(): void {
    const grid = document.activeElement === area && tableAt(area.value, area.selectionStart), count = area.value.replace(/\s/g, "").length;
    const key = grid ? "table" : JSON.stringify([count, list.map((n) => n.text)]);
    if (key === footed) return;
    footed = key;
    foot.replaceChildren(...(grid
      ? [h("span", {}, "表"), ...STEPS.map(([step, name]) => h("button", { type: "button", onmousedown: (e: Event) => e.preventDefault(), onclick: () => apply(editTable(area.value, area.selectionStart, step)) }, name)), h("small", {}, "Tab で次のセル")]
      : [h("span", {}, `${count.toLocaleString("ja-JP")} 文字`), list.length > 0 && h("details", {}, h("summary", {}, `確認すること ${list.length}`), h("ul", {}, list.map((n) => h("li", {}, h("span", {}, n.text),
        n.line !== undefined && h("button", { type: "button", onclick: () => self.go(n.line!, true) }, "その行へ"), n.act && h("button", { type: "button", onclick: n.act[1] }, n.act[0])))))].filter((x) => x !== false)));
  }

  // ---- 文書情報
  let shape = "";
  function drawInfo(): void {
    if (form.hidden) return;
    const { keys, columns } = on.info(), said = front(area.value);
    if (!said) { shape = ""; form.replaceChildren(h("p", { className: "hint" }, "原稿の先頭の文書情報（--- で囲んだ所）を読み取れません。書き方を確認してください")); return; }
    const all = [...new Set(["title", ...keys, ...Object.keys(said.fields).filter((k) => /^[\w.-]+$/.test(k))])].filter((k) => !["sheet", "theme", "masugrid", "ctrf", "variables"].includes(k));
    const rows = revisionsOf(area.value, columns), value = (k: string) => (k === "title" ? titleOf(area.value) : said.fields[k] ?? "");
    const next = JSON.stringify([all, columns, rows.length]);
    if (next === shape) { // 欄の並びが同じなら、値だけを入れ替える。書いている途中の欄には触れない
      for (const el of form.querySelectorAll<HTMLInputElement>("[data-key]")) { const [k, i] = el.dataset.key!.split("/") as [string, string?], v = i === undefined ? value(k) : rows[Number(i)]?.[k] ?? ""; if (el !== document.activeElement && el.value !== v) el.value = v; }
      return;
    }
    shape = next;
    const change = (text: string, alone = false) => { area.value = text; draw(); line = lineAt(area.selectionStart); on.input(text, alone); };
    const revise = (edit: (list: Record<string, string>[]) => void, alone = false) => { const list = structuredClone(revisionsOf(area.value, columns)); edit(list); change(setRevisions(area.value, columns ?? [], list), alone); if (alone) drawInfo(); };
    form.replaceChildren(
      h("div", { className: "md-fields" }, all.map((k) => h("label", {}, h("span", {}, labelOf(k)), h("input", { "data-key": k, value: value(k), autocomplete: "off", oninput: (e: Event) => { const v = (e.target as HTMLInputElement).value; change(k === "title" ? setTitle(area.value, v) : setFront(area.value, k, v)); } })))),
      ...(columns || rows.length ? [h("div", { className: "md-history" }, h("h3", {}, "変更履歴"), !columns && h("p", { className: "hint" }, "いまのテーマでは、変更履歴のページを出力しません"),
        rows.length > 0 && columns && (() => {
          const t = h("table", {}, h("thead", {}, h("tr", {}, columns.map((c) => h("th", {}, c.label.replace(/\n/g, ""))), h("th", {}, h("span", { className: "sr" }, "削除")))),
            h("tbody", {}, rows.map((r, i) => h("tr", {}, columns.map((c) => h("td", {}, h("input", { "data-key": `${c.field}/${i}`, value: r[c.field] ?? "", "aria-label": `${i + 1}行目の${c.label}`, oninput: (e: Event) => revise((l) => { (l[i] ??= {})[c.field] = (e.target as HTMLInputElement).value; }) }))),
              h("td", {}, h("button", { type: "button", "aria-label": `${i + 1}行目を削除`, title: "この行を削除", onclick: () => revise((l) => l.splice(i, 1), true) }, icon("close")))))));
          return h("div", { className: "md-wide" }, t);
        })(),
        columns && h("button", { type: "button", className: "button", onclick: () => { const now = new Date(), day = `${now.getFullYear()}/${String(now.getMonth() + 1).padStart(2, "0")}/${String(now.getDate()).padStart(2, "0")}`; revise((l) => l.push(Object.fromEntries(columns.map((c) => [c.field, c.field === "date" ? day : c.field === "author" ? l.at(-1)?.author ?? said.fields.author ?? "" : ""]))), true); } }, "履歴を追加"))] : []));
  }

  // ---- 打つ
  area.addEventListener("input", () => { draw(); caret(); on.input(area.value, false); });
  area.addEventListener("compositionstart", () => { composing = true; });
  area.addEventListener("compositionend", () => { composing = false; });
  area.addEventListener("beforeinput", (e) => { if (e.inputType === "historyUndo" || e.inputType === "historyRedo") { e.preventDefault(); on.undo(e.inputType === "historyRedo"); } });
  for (const name of ["focus", "blur"]) area.addEventListener(name, () => { if (name === "focus") line = -1; caret(); });
  document.addEventListener("selectionchange", () => { if (document.activeElement === area && !composing) caret(); });
  area.addEventListener("keydown", (e) => {
    if (e.isComposing || composing) return;
    const mod = e.metaKey || e.ctrlKey, pos = area.selectionStart, flat = pos === area.selectionEnd, done = (x: Edit | undefined, from?: number) => { if (x) { e.preventDefault(); apply(x, from); } };
    if (mod && !e.altKey && e.key.toLowerCase() === "b") { e.preventDefault(); return wrap(); }
    if (e.key === "Enter" && flat && !mod && !e.shiftKey) return done(kind[line] === "" ? enter(area.value, pos) : undefined);
    if (e.key !== "Tab" || mod || e.altKey) return;
    if (flat && tableAt(area.value, pos)) return done(editTable(area.value, pos, e.shiftKey ? "prev" : "next"));
    // 箇条書きと囲みの中だけ、字下げに使う。ほかでは、次の欄へ移る
    const a = lineAt(pos), b = lineAt(area.selectionEnd), some = lines.slice(a, b + 1);
    if (!some.every((l, i) => kind[a + i] === "code" || !l.trim() || /^\s*([-*+]|\d+[.)])\s/.test(l))) return;
    const next = some.map((l) => (e.shiftKey ? l.replace(/^ {1,2}/, "") : l.trim() || flat ? `  ${l}` : l)), from = startOf(a), body = next.join("\n"), text = area.value.slice(0, from) + body + area.value.slice(from + some.join("\n").length);
    done({ text, at: flat ? Math.max(from, pos + next[0]!.length - some[0]!.length) : from + body.length }, flat ? undefined : from);
  });
  area.addEventListener("paste", (e) => {
    const data = e.clipboardData, text = data?.getData("text/plain") ?? "", files = [...data?.files ?? []].filter((f) => f.type.startsWith("image/"));
    const table = text && kind[line] !== "code" && fromTsv(text);
    if (table) { e.preventDefault(); const a = area.selectionStart, rest = area.value.slice(0, a) + area.value.slice(area.selectionEnd); apply(insert(rest, a, table)); }
    else if (!text && files.length) { e.preventDefault(); on.images(files); }
  });
  // 紙の下の、何もない所を押しても書ける
  scroll.addEventListener("pointerdown", (e) => { if (e.target !== scroll) return; e.preventDefault(); area.focus({ preventScroll: true }); area.setSelectionRange(area.value.length, area.value.length); });

  const self: Writer = {
    get text() { return area.value; }, get line() { return Math.max(0, line); },
    set(text, top) {
      const old = area.value;
      if (top) composing = false;
      if (old === text || composing) return;
      let a = 0, b = 0;
      while (a < old.length && a < text.length && old[a] === text[a]) a++;
      while (b < old.length - a && b < text.length - a && old[old.length - 1 - b] === text[text.length - 1 - b]) b++;
      const live = document.activeElement === area, whole = a === 0 && b === 0;
      area.value = text;
      const at = top || whole || !old ? 0 : text.length - b;
      area.setSelectionRange(at, at);
      draw(); line = -1; caret();
      if (top || whole || !old) scroll.scrollTop = 0; else if (live) see(line);
      drawInfo();
    },
    go(n, focus) {
      see(n, true);
      const el = back.children[n];
      el?.classList.remove("is-hit"); void (el as HTMLElement | undefined)?.offsetWidth; el?.classList.add("is-hit");
      const at = startOf(n) + (focus ? lines[n]?.length ?? 0 : 0);
      if (focus) { area.focus({ preventScroll: true }); area.setSelectionRange(at, at); caret(); }
    },
    put: add,
    notes(next) { list = next; drawFoot(); },
    info: drawInfo,
    openInfo(open) { form.hidden = !open; info.setAttribute("aria-expanded", String(open)); shape = ""; drawInfo(); if (open) form.querySelector("input")?.focus(); },
    can(a, b) { undo.disabled = !a; redo.disabled = !b; },
    assets(n, open) { assets.textContent = n ? `アセット ${n}` : "アセット"; assets.setAttribute("aria-pressed", String(open)); },
  };
  return self;
}
