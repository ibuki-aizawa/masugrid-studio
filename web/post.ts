// 「書き出す」の中の、ギャラリーへの投稿。載らないものと公開される文字を見せてから、投稿のページへテーマを渡す。
import type { Kit } from "../src/build.ts";
import { GALLERY, galleryEntry, nameProblem, submitUrl } from "../src/gallery.ts";
import type { Plan } from "../src/guess.ts";
import type { Form } from "../src/read.ts";
import { field, h } from "./dom.ts";

/** 開いているかと、一覧に出す名前。様式の名前にはお客様の名前が入りやすいので、取り込んだテーマでは名前を空から始める */
const states = new WeakMap<Form, { open: boolean; name?: string }>();

export function postPart(form: Form, plan: Plan, kit: Kit | undefined): HTMLElement {
  const state = states.get(form) ?? { open: false };
  states.set(form, state);
  const box = h("div", { className: "post" });
  const draw = (): void => box.replaceChildren(
    h("h2", {}, "ギャラリーに投稿する"),
    h("p", { className: "hint" }, "作ったテーマを、", h("a", { href: GALLERY, target: "_blank", rel: "noopener" }, "テーマギャラリー"), "に載せて、みんなに使ってもらえます。GitHub アカウントが要ります。"),
    ...(state.open && kit ? review(form, plan, kit, state) : [h("div", { className: "row" }, h("button", { type: "button", className: "button", disabled: !kit, onclick: () => { state.open = true; draw(); box.querySelector("input")?.focus(); } }, "投稿する内容を確かめる"))]),
  );
  draw();
  return box;
}

function review(form: Form, plan: Plan, kit: Kit, state: { name?: string }): HTMLElement[] {
  const imported = !plan.base, name = () => state.name ?? (imported || nameProblem(plan.name) ? "" : plan.name);
  const { left, needs, words } = galleryEntry(form, plan, kit.data, name());
  const yaml = h("pre", { className: "code", tabIndex: 0 }), problem = h("p", { className: "hint", id: "post-problem", role: "status" });
  const input = h("input", { value: name(), autocomplete: "off", placeholder: "例: Soft Green", "aria-describedby": "post-problem", oninput: () => { state.name = input.value; update(); } });
  const go = h("a", { className: "button primary", target: "_blank", rel: "noopener", onclick: (e: Event) => {
    if (!nameProblem(name())) return;
    e.preventDefault();
    problem.className = "refused";
    input.focus();
  } }, "投稿のページへ進む");
  const update = (): void => {
    const text = galleryEntry(form, plan, kit.data, name()).yaml;
    yaml.textContent = text;
    go.href = submitUrl(text);
    problem.textContent = nameProblem(name()) ?? "";
    problem.className = "hint";
  };
  update();
  const list = (items: (string | HTMLElement)[]) => h("ul", { className: "notes" }, items.map((x) => h("li", {}, x)));
  return [
    field("一覧に出す名前（20文字まで）", input), problem,
    h("h3", {}, "載らないもの"),
    h("p", { className: "hint" }, left.length ? `ギャラリーは YAML だけを受け付けるので、次のものは載らないか、決まった形に変わります。${imported ? `表紙は、様式の色を使った、題を中央に置く形に変わります。` : ""}` : "この画面で決めた見た目は、すべて載ります。"),
    ...(left.length ? [list(left)] : []),
    ...needs.map((n) => h("p", { className: "hint need" }, n)),
    h("h3", {}, "公開されるもの"),
    h("p", { className: "hint" }, `名前、色、フォント、罫線の設定${words.length ? "と、次の文字です。" : "だけです。自分で書いた文字は、名前のほかに入りません。"}`),
    ...(words.length ? [list(words.map(([label, text]) => `${label}: ${text}`))] : []),
    h("p", { className: "caution" }, imported
      ? "お客様や会社の様式から作ったテーマです。公開してよいか、名前と上の文字に会社やお客様がわかるものがないかを、進む前に確かめてください。"
      : "会社やお客様の名前、個人情報が入っていないか、進む前に確かめてください。"),
    h("details", { "data-name": "post-yaml" }, h("summary", {}, h("span", {}, "投稿する YAML")), yaml),
    h("div", { className: "row" }, go),
    h("p", { className: "hint" }, "次のページで見た目を確かめ、説明を書いてから、GitHub で送ります。送るまでは公開されません。"),
  ];
}
