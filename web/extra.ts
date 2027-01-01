// ギャラリーに載っているテーマを、新規作成の選択肢に足す。同じ github.io の隣に置いてあるので、通信先はこのサイトだけで済む。
// 隣に無いとき（手元で開いたときなど）は、何も足さない。
import { STARTS, type Start } from "../src/scratch.ts";

const MAX_BYTES = 20_000;
let found: Promise<Start[]> | undefined;
export const gallery = (): Promise<Start[]> => found ??= (async () => {
  const get = async (path: string): Promise<string> => {
    const r = await fetch(new URL(`../masugrid-themes/${path}`, document.baseURI));
    if (!r.ok) throw new Error(`${path}: ${r.status}`);
    return r.text();
  };
  if (!/^https?:$/.test(location.protocol)) return [];
  const index = JSON.parse(await get("index.json")) as { format?: unknown; themes?: unknown };
  if (index.format !== 1 || !Array.isArray(index.themes)) return [];
  const fresh = (index.themes as { id?: unknown; name?: unknown }[]).filter((t): t is { id: string; name: string } => typeof t?.id === "string" && /^[a-z][a-z0-9-]*$/.test(t.id) && typeof t.name === "string" && !STARTS.some((s) => s.id === t.id));
  const all = await Promise.all(fresh.slice(0, 24).map(async ({ id, name }): Promise<Start | undefined> => {
    try { const yaml = await get(`themes/${id}/theme.yaml`); return yaml.length > MAX_BYTES ? undefined : { id, name, note: "ギャラリーのテーマ", yaml }; } catch { return undefined; }
  }));
  return all.filter((s) => s !== undefined);
})().catch(() => []);
