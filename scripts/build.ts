// ページを作る。node scripts/build.ts で dist/ に出す。--single <ファイル> を付けると、1枚の HTML にまとめる。
import { createHash } from "node:crypto";
import { cp, mkdir, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { join } from "node:path";
import { build, type BuildOptions } from "esbuild";

const MIT = `Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.`;
const root = join(import.meta.dirname, "..");
const single = process.argv.indexOf("--single");
const options: BuildOptions = {
  absWorkingDir: root, bundle: true, minify: true, write: false, legalComments: "none", charset: "utf8",
  target: ["es2023", "safari16.4"], loader: { ".xlsx": "binary", ".yaml": "text" }, metafile: true, logLevel: "warning",
};
const [main, mode, css] = await Promise.all([
  // 図を描く部品(Mermaid)は大きいので、分けておき、図のある原稿のときだけ読み込む。1枚の HTML にするときは分けられない
  build({ ...options, entryPoints: ["web/main.ts"], format: "esm", outdir: "dist", ...(single > 0 ? {} : { splitting: true, chunkNames: "chunks/[name]-[hash]" }) }),
  build({ ...options, entryPoints: ["masugrid/web/mode.ts"], format: "iife" }),
  build({ ...options, entryPoints: ["web/style.css"] }),
]);
const text = (r: { outputFiles?: { path: string; text: string }[] }) => r.outputFiles!.find((f) => !f.path.includes("/chunks/"))!.text;
const html = await readFile(join(root, "web/index.html"), "utf8");
/** 置き換えた文字列の $ を特別扱いさせない */
const swap = (s: string, from: string | RegExp, to: string) => {
  const next = s.replace(from, () => to);
  if (next === s) throw new Error(`index.html に ${from} がありません`);
  return next;
};
const licenses = await licenseText();

if (single > 0) {
  const inline = (js: string) => js.replaceAll("</script", "<\\/script").replaceAll("\uFFFD", "\\uFFFD");
  let page = swap(html, /<!-- お客様の様式を[^]*?form-action 'none'">\n/, "");
  page = swap(page, /<link rel="canonical"[^]*?<meta name="twitter:card".*\n/, ""); // 公開しているページの住所と画像なので、1枚にまとめたものには入れない
  page = swap(page, "</title>", `</title>\n<meta name="claude:search" content="Masugrid Studio の試作です。Markdown で仕様書を書き、表紙、見出し、表の見た目を同じ画面で編集して、Excel 方眼紙にエクスポートします。テーマだけを作ることも、Excel の様式をインポートすることもできます。">`);
  page = swap(page, '<script src="mode.js"></script>', `<script>${inline(text(mode))}</script>`);
  page = swap(page, '<link rel="stylesheet" href="style.css">', `<style>${text(css)}</style>`);
  page = swap(page, '<script type="module" src="main.js"></script>', `<script type="module">${inline(text(main))}</script>`);
  page = swap(page, 'ライブラリの著作権表示は<a href="licenses.txt">ライセンス一覧</a>にあります', "ライブラリの著作権表示は、このページの下にあります");
  page = swap(page, "</footer>", `<details class="wrap"><summary>ライセンス一覧</summary><pre class="code">${licenses.replaceAll("&", "&amp;").replaceAll("<", "&lt;")}</pre></details>\n</footer>`);
  await writeFile(process.argv[single + 1]!, page);
} else {
  const dist = join(root, "dist");
  await rm(dist, { recursive: true, force: true });
  await mkdir(join(dist, "chunks"), { recursive: true });
  for (const f of main.outputFiles!) if (f.path.includes("/chunks/")) await writeFile(f.path, f.contents);
  let page = html;
  for (const [name, r] of [["main.js", main], ["mode.js", mode], ["style.css", css]] as const) {
    await writeFile(join(dist, name), text(r));
    page = swap(page, `"${name}"`, `"${name}?v=${createHash("sha256").update(text(r)).digest("hex").slice(0, 10)}"`); // 更新したら読み直させる
  }
  await writeFile(join(dist, "index.html"), page);
  await writeFile(join(dist, "licenses.txt"), licenses);
  await cp(join(root, "web/og.png"), join(dist, "og.png"));
}

/** まとめた JavaScript に入ったライブラリの、著作権表示を集める */
async function licenseText(): Promise<string> {
  const dirs = new Set<string>(), inside = new Set<string>();
  for (const file of Object.keys(main.metafile!.inputs)) {
    // Mermaid は、ほかのライブラリを中に取り込んだ形で配られている。取り込み元はコメントに残っている(masugrid の web/build.mjs と同じ調べ方)
    if (file.includes("node_modules/")) for (const [, name, version] of (await readFile(join(root, file), "utf8")).matchAll(/node_modules\/\.pnpm\/((?:@[^+/]+\+)?[^@/]+)@(\d[\w.-]*?)(?=[_(/])/g)) inside.add(`${name!.replace("+", "/")}@${version}`);
    const m = /^(.*node_modules\/(?:@[^/]+\/)?[^/]+)\//.exec(file);
    if (m) dirs.add(m[1]!);
  }
  const parts = new Map<string, string>([["Masugrid", await readFile(join(root, "masugrid/LICENSE"), "utf8")]]);
  for (const dir of dirs) {
    const at = join(root, dir), names = await readdir(at);
    const pkg = JSON.parse(await readFile(join(at, "package.json"), "utf8")) as { name: string; version: string; license?: string; licenses?: { type: string }[] };
    const files = names.filter((f) => /^(licen[cs]e|copying|notice)/i.test(f) && !/\.(js|ts)$/i.test(f));
    const texts = await Promise.all(files.map((f) => readFile(join(at, f), "utf8")));
    if (!texts.length) {
      // 文面が付いていないものは MIT だけを受け付け、README の著作権表示を使う
      const readme = names.find((f) => /^readme/i.test(f));
      const notice = readme && /^\s*(Copyright .+|(?:MIT )?©.+)$/im.exec(await readFile(join(at, readme), "utf8"))?.[1];
      if ((pkg.license ?? pkg.licenses?.[0]?.type) !== "MIT" || !notice) throw new Error(`${pkg.name} の著作権表示が見つかりません`);
      texts.push(`${notice.trim()}\n\n${MIT}`);
    }
    // EPL-2.0 の elkjs は、ソースの入手方法を伝える決まりがある
    if (pkg.name === "elkjs") texts.unshift(`このライブラリは EPL-2.0 で配布しています。変更は加えていません。\nソースコードは https://github.com/kieler/elkjs と https://www.npmjs.com/package/elkjs/v/${pkg.version} から入手できます。`);
    if (pkg.name === "dompurify") texts.unshift("MPL-2.0 と Apache-2.0 のうち、Apache-2.0 を選んで使っています。");
    parts.set(`${pkg.name} ${pkg.version}`, texts.map((t) => t.trim()).join("\n\n"));
  }
  for (const id of inside) { // 配布物から写した文面を、masugrid の web/licenses に置いてある
    const name = id.replace(/@([^@]+)$/, " $1");
    if (parts.has(name)) continue;
    const body = await readFile(join(root, "masugrid/web/licenses", `${id}.txt`), "utf8").catch(() => { throw new Error(`Mermaid に取り込まれている ${id} の著作権表示が見つかりません`); });
    parts.set(name, body.startsWith(`${name}\n`) ? body.slice(name.length + 1) : body); // 1行目の名前は、見出しと重なる
  }
  return [...parts].sort(([a], [b]) => a.localeCompare(b)).map(([name, body]) => `${name}\n${"-".repeat(name.length)}\n${body.trim()}\n`).join("\n\n");
}
