// プレイグラウンド(Masugrid の変換ページ)から引き継いだ原稿とテーマを、編集を始められる形にする。
import { strToU8, zipSync } from "fflate";
import { parseSpec } from "../masugrid/src/parse.ts";
import type { Theme } from "../masugrid/src/theme.ts";
import { TEMPLATE, type Json } from "./build.ts";
import type { Plan } from "./guess.ts";
import type { Form } from "./read.ts";
import { fromTheme } from "./reopen.ts";
import { scratch, type Start } from "./scratch.ts";

/** masugrid の web/studio.ts が作る形。theme は設定を1つにまとめた JSON、template は雛形の xlsx(base64) */
export interface Handoff { version: 1; text: string; name: string; theme: string; template?: string; notes: string[] }

/** 渡された文字列を読む。形が違えば undefined */
export function read(json: string): Handoff | undefined {
  let v: Partial<Handoff> | null;
  try { v = JSON.parse(json) as typeof v; } catch { return undefined; }
  const text = (x: unknown): x is string => typeof x === "string";
  return v?.version === 1 && text(v.text) && text(v.name) && text(v.theme) && (v.template === undefined || text(v.template)) && Array.isArray(v.notes) && v.notes.every(text) ? v as Handoff : undefined;
}

export async function unpack({ text, name, theme, template, notes }: Handoff, begins: Start[]): Promise<{ form: Form; plan: Plan; notes: string[] }> {
  const own = JSON.parse(theme) as Json;
  let form: Form, plan: Plan;
  if (template) { // エクスポートしたテーマの zip と同じものなので、同じ読み方をする
    const data = Uint8Array.from(atob(template), (c) => c.charCodeAt(0));
    ({ form, plan } = await fromTheme(zipSync({ "theme.yaml": strToU8(JSON.stringify({ ...own, excelTemplate: TEMPLATE })), [TEMPLATE]: data }), begins));
    plan.name = `${name} をもとにしたテーマ`;
  } else {
    const side = (own.page as Partial<Theme["page"]> | undefined)?.orientation;
    ({ form, plan } = await scratch({ id: "playground", name, note: "", yaml: theme }, side === "landscape" ? "landscape" : "portrait"));
  }
  // プレビューの題や日付も、原稿の先頭に書かれた値で見せる
  try {
    const { theme: _, masugrid: __, ...fields } = parseSpec(text).fields;
    for (const [k, v] of Object.entries(fields)) if (v?.trim()) plan.samples[k] = v;
  } catch { /* 原稿の書き間違いは、変換したときに画面に出る */ }
  return { form, plan, notes: [...notes] };
}
