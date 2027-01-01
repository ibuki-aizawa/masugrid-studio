// ドラフト。編集画面を閉じる前の様子を、そのまま1つの値にする。ファイル(zip)にもエクスポートできる。
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { SpecError } from "../masugrid/src/index.ts";
import type { Plan } from "./guess.ts";
import type { Form } from "./read.ts";

/** 保存する中身。form はインポートした様式か、はじめから作るときの白い方眼 */
export interface Draft {
  form: Form; plan: Plan;
  /** 画面で直した変数。null は元の文字のまま */
  manual: Record<string, string | null>;
  /** 原稿。書いていなければ、テーマに合わせたサンプル */
  own?: string;
  /** 仕様書として作っているか。なければテーマ */
  doc?: boolean;
  /** 別の .md を開く前の原稿。own がないのは、サンプルだったとき */
  before?: { own?: string };
  /** 原稿に貼る画像。名前で引く */
  images?: Record<string, Uint8Array>;
  /** 何をもとにしたかの説明 */
  source: string;
  /** 最後に直していた手順とシート */
  step: string; sheet: number;
}

const APP = "masugrid-studio";
/** 中身の形を、前の版では読めないように変えたら増やす */
const VERSION = 1;
const MAIN = "draft.json";

// Map、画像、undefined は JSON に入らないので、印を付けた形に置き換える
type Packed = { $map: [unknown, unknown][] } | { $file: string } | { $none: true };

export function toFile(draft: Draft): Uint8Array {
  const files: Record<string, Uint8Array> = {}, names = new Map<Uint8Array, string>();
  const json = JSON.stringify({ app: APP, version: VERSION, draft: pack(draft) });
  function pack(v: unknown): unknown {
    if (v === undefined) return { $none: true } satisfies Packed;
    if (v instanceof Uint8Array) {
      let name = names.get(v);
      if (!name) { names.set(v, name = `files/${names.size}`); files[name] = v; }
      return { $file: name } satisfies Packed;
    }
    if (v instanceof Map) return { $map: [...v].map(([k, x]) => [k, pack(x)]) } satisfies Packed;
    if (Array.isArray(v)) return v.map(pack);
    return typeof v === "object" && v !== null ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, pack(x)])) : v;
  }
  return zipSync({ [MAIN]: strToU8(json), ...files }, { mtime: new Date() });
}

export function fromFile(data: Uint8Array): Draft {
  let zip: Record<string, Uint8Array>, all: { app?: unknown; version?: unknown; draft?: unknown };
  try { zip = unzipSync(data); } catch { throw new SpecError("zip を読み込めません"); }
  if (!zip[MAIN]) { // Safari が勝手に展開したフォルダーを圧縮し直すと、中身が1つ下の階に入る
    const at = Object.keys(zip).find((n) => n.endsWith(`/${MAIN}`) && n.split("/").length === 2)?.slice(0, -MAIN.length);
    if (at) zip = Object.fromEntries(Object.entries(zip).filter(([n]) => n.startsWith(at)).map(([n, data]) => [n.slice(at.length), data]));
  }
  if (!zip[MAIN]) throw new SpecError("Studio で保存したファイルではありません");
  try { all = JSON.parse(strFromU8(zip[MAIN])) as typeof all; } catch { throw new SpecError("ファイルが壊れています"); }
  if (all?.app !== APP) throw new SpecError("Studio で保存したファイルではありません");
  if (typeof all.version !== "number" || all.version > VERSION) throw new SpecError("新しい版の Studio で保存したファイルです。このページを再読み込みしてください");
  const unpack = (v: unknown): unknown => {
    if (Array.isArray(v)) return v.map(unpack);
    if (typeof v !== "object" || v === null) return v;
    const { $file, $map, $none } = v as { $file?: unknown; $map?: unknown; $none?: unknown };
    if ($none === true) return undefined;
    if (typeof $file === "string") { const file = zip[$file]; if (!file) throw new SpecError("ファイルが壊れています"); return file; }
    if (Array.isArray($map)) return new Map($map.map((e) => [(e as unknown[])[0], unpack((e as unknown[])[1])]));
    return Object.fromEntries(Object.entries(v).map(([k, x]) => [k, unpack(x)]));
  };
  const draft = unpack(all.draft);
  if (!sound(draft)) throw new SpecError("ファイルが壊れています");
  return draft;
}

const object = (v: unknown): v is Record<string, unknown> => typeof v === "object" && v !== null && !Array.isArray(v);
/** 画面が開ける形か。細かい中身までは見ない */
export function sound(v: unknown): v is Draft {
  if (!object(v) || !object(v.form) || !object(v.plan) || !object(v.manual) || typeof v.source !== "string" || typeof v.step !== "string" || typeof v.sheet !== "number") return false;
  if (v.images !== undefined && !(object(v.images) && Object.values(v.images).every((x) => x instanceof Uint8Array))) return false;
  if (![undefined, "string"].includes(v.own === undefined ? undefined : typeof v.own) || (v.before !== undefined && !object(v.before))) return false;
  const { sheets } = v.form, { plan } = v;
  return Array.isArray(sheets) && sheets.length > 0 && v.sheet in sheets
    && sheets.every((s) => object(s) && typeof s.name === "string" && s.cells instanceof Map && s.formulas instanceof Map && [s.merges, s.pictures, s.shapes, s.colPx, s.rowPx].every(Array.isArray) && (s.pictures as unknown[]).every((p) => object(p) && p.data instanceof Uint8Array))
    && typeof plan.name === "string" && object(plan.look) && [plan.texts, plan.samples, plan.area].every(object) && Array.isArray(plan.gone)
    && Array.isArray(plan.parts) && plan.parts.every((p) => object(p) && typeof p.id === "string" && (p.kind !== "image" || p.data instanceof Uint8Array));
}
