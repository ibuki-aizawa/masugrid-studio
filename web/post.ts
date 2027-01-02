// ギャラリーへの投稿のモーダル。含まれないものと公開される文字を見せてから、投稿ページへテーマを渡す。
import type { Kit } from "../src/build.ts";
import { GALLERY, galleryEntry, nameProblem, submitUrl } from "../src/gallery.ts";
import type { Plan } from "../src/guess.ts";
import type { Form } from "../src/read.ts";
import { field, h, icon } from "./dom.ts";

const box = document.getElementById("post") as HTMLDialogElement;
let outside = false; // 外側で押し始めたか。中の文字を選んで外で離したときは、閉じない
box.addEventListener("pointerdown", (e) => { outside = e.target === box; });
box.addEventListener("click", (e) => { if (outside && e.target === box) box.close(); });
// 開いている間にプロパティの欄が作り直されることがあるので、戻り先は自分で探す
box.addEventListener("close", () => document.getElementById("post-open")?.focus());

/** memo に書いた名前を残すので、閉じて開き直しても続きから書ける。様式の名前にはお客様の名前が入りやすいので、インポートしたテーマでは空から始める */
export function openPost(form: Form, plan: Plan, kit: Kit, memo: { name?: string }): void {
  const imported = !plan.base, name = () => memo.name ?? (imported || nameProblem(plan.name) ? "" : plan.name);
  const { left, needs, words, template, images } = galleryEntry(form, plan, kit, name());
  const yaml = h("pre", { className: "code", tabIndex: 0 }), problem = h("p", { className: "hint", id: "post-problem", role: "status" });
  const input = h("input", { value: name(), autocomplete: "off", placeholder: "例: Soft Green", "aria-describedby": "post-problem", oninput: () => { memo.name = input.value; update(); } });
  const go = h("a", { className: "button primary", target: "_blank", rel: "noopener", onclick: (e: Event) => {
    if (!nameProblem(name())) return;
    e.preventDefault();
    problem.className = "refused";
    input.focus();
  } }, "投稿ページへ進む");
  const update = (): void => {
    const text = galleryEntry(form, plan, kit, name()).yaml;
    yaml.textContent = text;
    go.href = submitUrl(text, template) ?? `${GALLERY}submit.html`;
    problem.textContent = nameProblem(name()) ?? "";
    problem.className = "hint";
  };
  update();
  const list = (items: string[]) => h("ul", { className: "notes" }, items.map((x) => h("li", {}, x)));
  box.replaceChildren(
    h("div", { className: "modal-head" }, h("h2", { id: "post-title" }, "ギャラリーに投稿"), h("button", { type: "button", className: "icon", "aria-label": "閉じる", title: "閉じる", onclick: () => box.close() }, icon("close"))),
    h("div", { className: "modal-body" },
      h("p", { className: "hint" }, "作ったテーマを、", h("a", { href: GALLERY, target: "_blank", rel: "noopener" }, "テーマギャラリー"), "で公開します。GitHub アカウントが必要です。"),
      field("ギャラリーでの表示名（20文字まで）", input), problem,
      h("h3", {}, "投稿に含まれないもの"),
      h("p", { className: "hint" }, left.length ? "インポートした様式のテーマは、YAML だけを投稿します。次のものは含まれないか、決まったレイアウトに変わります。表紙は、様式の色を使った、題名を中央に置くレイアウトになります。" : template ? "Studio で設定したスタイルは、表紙とヘッダーフッターの枠も含めて、すべて含まれます。" : "Studio で設定したスタイルは、すべて含まれます。"),
      left.length > 0 && list(left),
      needs.map((n) => h("p", { className: "hint need" }, n)),
      h("h3", {}, "公開されるもの"),
      h("p", { className: "hint" }, `名前、色、フォント、罫線の設定${template ? `、表紙と枠の Excel テンプレート${images ? `（画像 ${images} 個）` : ""}` : ""}${words.length ? "と、次のテキストです。" : "だけです。自分で書いたテキストは、名前のほかに含まれません。"}`),
      words.length > 0 && list(words.map(([label, text]) => `${label}: ${text}`)),
      template && !submitUrl("", template) && h("p", { className: "hint need" }, "画像が大きいため、次のページへ自動では渡せません。先に「テーマをエクスポート（zip）」で保存し、次のページでその zip を選んでください。"),
      h("p", { className: "caution" }, imported
        ? "お客様や会社の様式から作ったテーマです。公開してよいか、名前と上のテキストに会社やお客様がわかるものがないかを、進む前に確認してください。"
        : "会社やお客様の名前、個人情報が含まれていないか、進む前に確認してください。"),
      h("details", {}, h("summary", {}, h("span", {}, "投稿する YAML")), yaml)),
    h("div", { className: "modal-foot" }, h("p", { className: "hint" }, "次のページでプレビューを確認し、説明を書いて GitHub で送信します。送信するまで公開されません。"), h("div", { className: "row" }, h("button", { type: "button", className: "button", onclick: () => box.close() }, "キャンセル"), go)));
  box.showModal();
  input.focus();
}
