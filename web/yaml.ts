// テーマの YAML の欄。画面で直すと文字が変わり、文字を直すと画面が変わる。
// 誤りのある間は、画面もエクスポートも直前の内容のままにし、行と直し方を出す。
import type { Problem } from "../src/yaml.ts";
import { h, icon } from "./dom.ts";

export interface YamlPane {
  /** いまの決めごとから作った文字と、選んでいるものの行 */
  sync(text: string, line: number | undefined): void;
  /** ほかのテーマを開いたので、書きかけも忘れる */
  reset(): void;
  focus(): void;
}
/** 1行を、コメント、項目の名前、値に分ける */
function paint(line: string): (Node | string)[] {
  const m = /^(\s*(?:- )?)((?:"[^"]*"|'[^']*'|[^\s#:"'{[][^#:]*?))(:)(?=\s|$)(.*)$/.exec(line), body = m ? m[4]! : line, at = /(^|\s)#/.exec(body.replace(/"[^"]*"|'[^']*'/g, (q) => "_".repeat(q.length)));
  const rest = at ? [body.slice(0, at.index + at[1]!.length), h("i", {}, body.slice(at.index + at[1]!.length))] : [body];
  return m ? [m[1]!, h("b", {}, m[2]!), m[3]!, ...rest] : rest;
}

export function yamlPane(host: HTMLElement, on: { apply(text: string): Promise<Problem[]>; close(): void }): YamlPane {
  let good = "", next: string | undefined, problems: Problem[] = [], stash: string | undefined, mark: number | undefined, timer = 0, turn = 0, asked = false;
  const area = h("textarea", { id: "yaml-text", spellcheck: false, autocapitalize: "off", autocomplete: "off", wrap: "off", "aria-label": "テーマの YAML", "aria-describedby": "yaml-says" });
  const back = h("div", { className: "yaml-back", "aria-hidden": "true" }), says = h("div", { id: "yaml-says", role: "status" }), scroll = h("div", { className: "yaml-scroll" }, h("div", { className: "yaml-page" }, back, area));
  host.replaceChildren(h("div", { className: "yaml-head" }, h("h2", {}, "theme.yaml"), h("button", { type: "button", className: "icon", "aria-label": "YAML を閉じる", title: "閉じる", onclick: () => on.close() }, icon("close"))), scroll, says);

  const draw = () => {
    const lines = area.value.split("\n"), bad = new Set(problems.map((p) => p.line));
    back.replaceChildren(...lines.map((l, i) => h("div", { className: [bad.has(i) && "is-bad", i === mark && "is-at"].filter(Boolean).join(" ") }, ...paint(l), l ? "" : h("br"))));
    area.style.width = ""; area.style.width = `${Math.max(back.scrollWidth, area.scrollWidth)}px`;
  };
  const tell = () => says.replaceChildren(...(problems.length ? [
    h("p", {}, "直すまで、画面とエクスポートは直前の内容のままです"),
    h("ul", {}, problems.map((p) => h("li", {}, p.line === undefined ? "" : h("button", { type: "button", className: "link", onclick: () => go(p.line!) }, `${p.line + 1} 行目`), p.text))),
  ] : stash !== undefined ? [h("p", {}, "画面で変更したので、書きかけの YAML を外しました"), h("button", { type: "button", className: "button", onclick: () => { const t = stash!; put(t); area.focus(); read(0); } }, "書きかけに戻す")] : []));
  const put = (text: string) => { const top = scroll.scrollTop; area.value = text; stash = undefined; problems = []; draw(); tell(); scroll.scrollTop = top; };
  const see = (line: number) => { const el = back.children[line] as HTMLElement | undefined; if (el && (el.offsetTop < scroll.scrollTop + 8 || el.offsetTop + el.offsetHeight > scroll.scrollTop + scroll.clientHeight - 8)) scroll.scrollTop = Math.max(0, el.offsetTop - scroll.clientHeight * 0.3); };
  const go = (line: number) => { const at = area.value.split("\n").slice(0, line).join("\n").length + (line ? 1 : 0); area.focus({ preventScroll: true }); area.setSelectionRange(at, at); see(line); };
  const read = (wait: number) => {
    const mine = ++turn;
    asked = true;
    clearTimeout(timer);
    timer = setTimeout(async () => {
      const text = area.value, found = text === good ? [] : await on.apply(text);
      if (mine !== turn) return; // 待つ間に、また書いた
      asked = false; problems = found;
      if (!found.length) good = text;
      draw(); tell();
    }, wait) as unknown as number;
  };
  area.addEventListener("input", () => { stash = undefined; draw(); read(problems.length ? 250 : 450); });
  area.addEventListener("blur", () => { if (next !== undefined && !asked && !problems.length) { const t = next; next = undefined; if (t !== area.value) { good = t; put(t); } } });
  area.addEventListener("keydown", (e) => {
    if (e.isComposing || e.metaKey || e.ctrlKey || e.altKey) return;
    const type = (s: string) => { e.preventDefault(); document.execCommand("insertText", false, s); };
    if (e.key === "Tab" && !e.shiftKey) type("  ");
    if (e.key === "Enter") { const line = area.value.slice(0, area.selectionStart).split("\n").at(-1)!; type(`\n${/^\s*/.exec(line)![0]}${/:\s*(#.*)?$/.test(line) ? "  " : ""}`); }
  });
  return {
    sync(text, line) {
      const moved = mark !== line;
      mark = line;
      if (text !== good) {
        if (asked) next = text; // 読んでいる途中。終わってから合わせる
        else if (problems.length) { const t = area.value; good = text; put(text); stash = t; tell(); }
        else if (document.activeElement === area) next = text;
        else { good = text; put(text); }
      }
      if (moved) { draw(); if (line !== undefined && document.activeElement !== area) see(line); }
    },
    reset() { clearTimeout(timer); turn++; asked = false; problems = []; stash = next = undefined; good = ""; mark = undefined; area.value = ""; scroll.scrollTop = 0; tell(); },
    focus: () => area.focus({ preventScroll: true }),
  };
}
