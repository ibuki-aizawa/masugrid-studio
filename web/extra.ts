// ギャラリーに載っているテーマを、新規作成の選択肢に足す。同じ github.io の隣に置いてあるので、通信先はこのサイトだけで済む。
// 隣に無いとき（手元で開いたときなど）は、何も足さない。
import { TEMPLATE } from "../src/build.ts";
import { STARTS, type Start } from "../src/scratch.ts";

const MAX_BYTES = 20_000, MAX_TEMPLATE = 2_000_000; // ギャラリーの決まりと同じ
let found: Promise<Start[]> | undefined;
export const gallery = (): Promise<Start[]> => found ??= (async () => {
  const get = async (path: string): Promise<Response> => {
    const r = await fetch(new URL(`../masugrid-themes/${path}`, document.baseURI));
    if (!r.ok) throw new Error(`${path}: ${r.status}`);
    return r;
  };
  if (!/^https?:$/.test(location.protocol)) return [];
  const index = await (await get("index.json")).json() as { format?: unknown; themes?: unknown };
  if (index.format !== 1 || !Array.isArray(index.themes)) return [];
  const fresh = (index.themes as { id?: unknown; name?: unknown; template?: unknown }[]).filter((t): t is { id: string; name: string; template?: unknown } => typeof t?.id === "string" && /^[a-z][a-z0-9-]*$/.test(t.id) && typeof t.name === "string" && !STARTS.some((s) => s.id === t.id));
  const all = await Promise.all(fresh.slice(0, 24).map(async ({ id, name, template }): Promise<Start | undefined> => {
    try {
      const yaml = await (await get(`themes/${id}/theme.yaml`)).text(), start: Start = { id, name, note: "ギャラリーのテーマ", yaml };
      if (template === TEMPLATE) start.template = new Uint8Array(await (await get(`themes/${id}/${TEMPLATE}`)).arrayBuffer());
      return yaml.length > MAX_BYTES || (start.template?.length ?? 0) > MAX_TEMPLATE ? undefined : start;
    } catch { return undefined; }
  }));
  return all.filter((s) => s !== undefined);
})().catch(() => []);
