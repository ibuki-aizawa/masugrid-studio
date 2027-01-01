// プレイグラウンドから原稿とテーマを受け取る。このタブの中(sessionStorage)にあり、受け取ったらすぐに消す。
import type { Diagram, DiagramSource } from "../masugrid/src/index.ts";
import { read, type Handoff } from "../src/handoff.ts";

const KEY = "masugrid-handoff"; // masugrid の web/studio.ts と合わせる

/** missing は、渡されたはずのものがないとき。ふつうに開いたときは undefined */
export function takeHandoff(): Handoff | "missing" | undefined {
  const sent = location.hash === "#from=playground";
  let json: string | null = null;
  try { json = sessionStorage.getItem(KEY); sessionStorage.removeItem(KEY); } catch { /* 使えないブラウザーでは、渡されることもない */ }
  if (!sent) return undefined;
  history.replaceState(null, "", location.pathname + location.search);
  return (json && read(json)) || "missing";
}

// ---- この画面では描けない図と画像の、代わりの枠

async function box(text: string): Promise<{ data: Uint8Array; width: number; height: number }> {
  const width = 480, height = 180, canvas = document.createElement("canvas"), k = 2;
  canvas.width = width * k; canvas.height = height * k;
  const g = canvas.getContext("2d")!;
  g.scale(k, k);
  g.fillStyle = "#f2f4f6"; g.fillRect(0, 0, width, height);
  g.strokeStyle = "#8a98a5"; g.setLineDash([6, 4]); g.strokeRect(1, 1, width - 2, height - 2);
  g.fillStyle = "#4f6272"; g.font = "16px sans-serif"; g.textAlign = "center"; g.textBaseline = "middle";
  g.fillText(text, width / 2, height / 2, width - 40);
  const blob = await new Promise<Blob | null>((ok) => canvas.toBlob(ok));
  if (!blob) throw new Error("図の枠を描けません");
  return { data: new Uint8Array(await blob.arrayBuffer()), width, height };
}
const drawn = new Map<string, ReturnType<typeof box>>();
const once = (text: string) => { let b = drawn.get(text); if (!b) drawn.set(text, b = box(text)); return b; };

export const imageBox = async (path: string): Promise<Uint8Array> => (await once(`画像 ${path.replace(/^.*[\\/]/, "")}`)).data;
export const diagramBoxes = (sources: DiagramSource[]): Promise<Diagram[]> => Promise.all(sources.map(async ({ code }) => {
  const title = /^\s*accTitle\s*:\s*(.+?)\s*$/m.exec(code)?.[1] ?? "";
  return { ...await once("Mermaid の図"), title, alt: title || "Mermaid の図" };
}));
/** 原稿に、枠だけになるものがあるか */
export const hasBoxes = (text: string): boolean => /^\s*(?:```+|~~~+)\s*mermaid\b|!\[[^\]]*\]\(/im.test(text);
