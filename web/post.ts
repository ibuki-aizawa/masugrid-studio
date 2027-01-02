// ギャラリーへの投稿のモーダル。含まれないものと公開される文字を見せてから、投稿ページへテーマを渡す。
// インポートした様式は、初めは YAML だけにする。表紙と枠も含めるときは、残る文字と画像を全部見せ、公開してよいかを確かめてもらう。
import { strToU8, zipSync } from "fflate";
import { TEMPLATE, type Kit } from "../src/build.ts";
import { GALLERY, galleryEntry, nameProblem, submitUrl } from "../src/gallery.ts";
import type { Plan } from "../src/guess.ts";
import type { Form } from "../src/read.ts";
import { check, field, h, icon } from "./dom.ts";
import { save } from "./save.ts";

const box = document.getElementById("post") as HTMLDialogElement;
let outside = false; // 外側で押し始めたか。中の文字を選んで外で離したときは、閉じない
box.addEventListener("pointerdown", (e) => { outside = e.target === box; });
box.addEventListener("click", (e) => { if (outside && e.target === box) box.close(); });
// 開いている間にプロパティの欄が作り直されることがあるので、戻り先は自分で探す
box.addEventListener("close", () => document.getElementById("post-open")?.focus());

/** memo に書いた名前と選んだものを残すので、閉じて開き直しても続きから書ける。様式の名前にはお客様の名前が入りやすいので、インポートしたテーマでは空から始める */
export function openPost(form: Form, plan: Plan, kit: Kit, memo: { name?: string; whole?: boolean }): void {
  const imported = !plan.base, name = () => memo.name ?? (imported || nameProblem(plan.name) ? "" : plan.name);
  const entry = () => galleryEntry(form, plan, kit, name(), memo.whole);
  const yaml = h("pre", { className: "code", tabIndex: 0 }), problem = h("p", { className: "hint", id: "post-problem", role: "status" }), unsure = h("p", { className: "refused", role: "status" });
  let agreed = false, urls: string[] = [];
  const input = h("input", { value: name(), autocomplete: "off", placeholder: "例: Soft Green", "aria-describedby": "post-problem", oninput: () => { memo.name = input.value; update(); } });
  const consent = (): HTMLInputElement | null => box.querySelector("#post-consent input");
  /** 足りないものがあれば、その欄へ移って知らせる */
  const ready = (): boolean => {
    unsure.textContent = memo.whole && !agreed ? "公開してよいかを確認して、チェックを入れてください" : "";
    if (nameProblem(name())) { problem.className = "refused"; input.focus(); return false; }
    if (unsure.textContent) { consent()?.focus(); return false; }
    return true;
  };
  const go = h("a", { className: "button primary", target: "_blank", rel: "noopener", onclick: (e: Event) => { if (!ready()) e.preventDefault(); } }, "投稿ページへ進む");
  const update = (): void => {
    const e = entry();
    yaml.textContent = e.yaml;
    go.href = submitUrl(e.yaml, e.template, imported && !e.template) ?? `${GALLERY}submit.html`;
    problem.textContent = nameProblem(name()) ?? "";
    problem.className = "hint";
  };
  const download = async (): Promise<void> => {
    if (!ready()) return;
    const e = entry();
    await save(`${name().trim().replace(/[\\/:*?"<>|]/g, "_")}.zip`, zipSync({ "theme.yaml": strToU8(e.yaml), [TEMPLATE]: e.template! }), "application/zip");
  };
  const list = (items: string[]) => h("ul", { className: "notes" }, items.map((x) => h("li", {}, x)));
  const content = h("div");
  const show = (): void => {
    const { left, needs, words, template, images } = entry();
    for (const u of urls) URL.revokeObjectURL(u);
    urls = images.map((p) => URL.createObjectURL(new Blob([p.data as BlobPart], { type: `image/${p.ext}` })));
    content.replaceChildren(
      ...(memo.whole ? [] : [h("h3", {}, "投稿に含まれないもの"),
        h("p", { className: "hint" }, left.length ? "次のものは含まれないか、決まったレイアウトに変わるので、Studio とは違う見た目になります。表紙は、様式の色を使った、題名を中央に置くレイアウトになります。" : template ? "Studio で設定したスタイルは、表紙とヘッダーフッターの枠も含めて、すべて含まれます。" : `Studio で設定したスタイルは、すべて含まれます。${plan.cover >= 0 ? "表紙は、形を変えていないのでテンプレートを付けません。行の間隔が少し変わり、原稿に承認欄（approval）を書いた文書では押印欄も付きます。" : ""}`),
        ...(left.length ? [list(left)] : [])]),
      ...needs.map((n) => h("p", { className: "hint need" }, n)),
      h("h3", {}, "公開されるもの"),
      h("p", { className: "hint" }, `名前、色、フォント、罫線の設定${template ? `、表紙と枠の Excel テンプレート${images.length ? `（画像 ${images.length} 個）` : ""}` : ""}${words.length ? `と、次のテキスト${memo.whole ? "（様式にもとからあるものの全部）" : ""}です。` : "だけです。自分で書いたテキストは、名前のほかに含まれません。"}`),
      ...(words.length ? [list(words.map(([label, text]) => `${label}: ${text}`))] : []),
      ...(urls.length ? [h("div", { className: "post-images" }, urls.map((src, i) => h("img", { src, alt: images[i]!.alt || `画像 ${i + 1}` })))] : []),
      ...(template && !submitUrl("", template) ? [h("div", { className: "need" }, h("p", { className: "hint" }, "画像が大きいため、次のページへ自動では渡せません。先に zip をダウンロードし、次のページで選んでください。"), h("button", { type: "button", className: "button", onclick: () => void download() }, "zip をダウンロード"))] : []),
      memo.whole
        ? h("div", { className: "caution", id: "post-consent" }, check("この様式は、上のテキストと画像も含めて、公開してよいものです。お客様や会社の様式なら、許可を得ています。", agreed, (on) => { agreed = on; unsure.textContent = ""; }), unsure)
        : h("p", { className: "caution" }, imported
          ? "お客様や会社の様式から作ったテーマです。公開してよいか、名前と上のテキストに会社やお客様がわかるものがないかを、進む前に確認してください。"
          : "会社やお客様の名前、個人情報が含まれていないか、進む前に確認してください。"));
    update();
  };
  show();
  const choice = imported && Boolean(form.sheets[plan.cover] ?? form.sheets[plan.body]) && h("div", { className: "post-whole" },
    check("表紙とヘッダーフッターの枠も含める（Excel テンプレート）", memo.whole === true, (on) => { memo.whole = on; agreed = false; show(); }),
    h("p", { className: "hint" }, "インポートした様式のテーマは、最初は YAML だけを投稿します。公開してよい様式なら、含めると Studio と同じ見た目になります。変数のセルに付く薄い青は Studio だけの目印で、投稿には含まれません。"));
  box.replaceChildren(
    h("div", { className: "modal-head" }, h("h2", { id: "post-title" }, "ギャラリーに投稿"), h("button", { type: "button", className: "icon", "aria-label": "閉じる", title: "閉じる", onclick: () => box.close() }, icon("close"))),
    h("div", { className: "modal-body" },
      h("p", { className: "hint" }, "作ったテーマを、", h("a", { href: GALLERY, target: "_blank", rel: "noopener" }, "テーマギャラリー"), "で公開します。GitHub アカウントが必要です。"),
      field("ギャラリーでの表示名（20文字まで）", input), problem, choice, content,
      h("details", {}, h("summary", {}, h("span", {}, "投稿する YAML")), yaml)),
    h("div", { className: "modal-foot" }, h("p", { className: "hint" }, "次のページでプレビューを確認し、説明を書いて GitHub で送信します。送信するまで公開されません。"), h("div", { className: "row" }, h("button", { type: "button", className: "button", onclick: () => box.close() }, "キャンセル"), go)));
  box.showModal();
  input.focus();
}
