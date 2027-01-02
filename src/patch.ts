// 画面で変えたところだけを、手で書いた YAML に書き込む。コメント、並び順、書かずに省いたところは、そのまま残す。
import { parse, parseDocument, type Document } from "yaml";
import { coerce } from "../masugrid/src/theme.ts";

export type Json = Record<string, unknown>;
export const isMap = (v: unknown): v is Json => typeof v === "object" && v !== null && !Array.isArray(v);
export const eq = (a: unknown, b: unknown): boolean => {
  if (isMap(a) && isMap(b)) { const keys = Object.keys(a); return keys.length === Object.keys(b).length && keys.every((k) => k in b && eq(a[k], b[k])); }
  if (Array.isArray(a) && Array.isArray(b)) return a.length === b.length && a.every((x, i) => eq(x, b[i]));
  return a === b;
};
/** 違うところ。to がなければ、消えたところ */
export function diff(from: Json, to: Json, path: string[] = []): { path: string[]; to?: unknown }[] {
  return [...new Set([...Object.keys(from), ...Object.keys(to)])].flatMap((k) => {
    const at = [...path, k], a = from[k], b = to[k];
    if (b === undefined) return a === undefined ? [] : [{ path: at }];
    return isMap(a) && isMap(b) ? diff(a, b, at) : eq(a, b) ? [] : [{ path: at, to: b }];
  });
}
export const pick = (data: unknown, path: readonly string[]): unknown => path.reduce<unknown>((v, k) => (isMap(v) ? v[k] : undefined), data);

export const readYaml = (text: string): unknown => coerce(parse(text, { schema: "failsafe" }));

/** from から to への違いを、YAML の文字に書き込む。書き込めない形なら undefined */
export function patch(text: string, from: Json, to: Json): string | undefined {
  const changes = diff(from, to);
  if (!changes.length) return text;
  try {
    const doc = parseDocument(text) as Document;
    for (const c of changes) {
      if (!("to" in c)) { if (doc.hasIn(c.path)) doc.deleteIn(c.path); continue; }
      for (let n = 1; n < c.path.length; n++) { const up = c.path.slice(0, n), v = doc.getIn(up); if (v === null || (v !== undefined && typeof v !== "object")) { doc.setIn(up, doc.createNode({})); break; } }
      doc.setIn(c.path, typeof c.to === "object" && c.to !== null ? doc.createNode(c.to) : c.to); // 1つの値なら、後ろのコメントが残る
    }
    const out = doc.toString({ lineWidth: 0 }), read = readYaml(out);
    return changes.every((c) => ("to" in c ? eq(pick(read, c.path), c.to) : pick(read, c.path) === undefined)) ? out : undefined;
  } catch { return undefined; }
}
