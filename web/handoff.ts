// プレイグラウンドから原稿とテーマを受け取る。このタブの中(sessionStorage)にあり、受け取ったらすぐに消す。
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
