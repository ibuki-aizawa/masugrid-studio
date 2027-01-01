// 原稿の Mermaid の図を描く。描き方はプレイグラウンドと同じもの(masugrid の web/diagrams.ts)で、同じ原稿とテーマなら同じ絵になる。
// Studio は直すたびに変換し直すので、描いた図を覚えておき、図の中身かテーマの設定が変わったものだけを描き直す。
import type { Diagram, DiagramSource, Theme } from "../masugrid/src/index.ts";
import { renderDiagrams } from "../masugrid/web/diagrams.ts";

type Settings = Theme["mermaid"];
type Picture = Pick<Diagram, "data" | "width" | "height">;
export interface Taken {
  diagrams: Diagram[];
  /** まだ描いている図があり、代わりの絵が入っている */
  waiting: boolean;
  /** 図にできなかった理由。代わりに、理由を書いた枠が入っている */
  broken: string[];
}
const SPARE = 30; // いま使っていない図を、元に戻すときのために覚えておく数
const pause = (ms: number) => new Promise((r) => setTimeout(r, ms));
const titleOf = (code: string) => /^\s*accTitle\s*:\s*(.+?)\s*$/m.exec(code)?.[1] ?? "";

export function figures(render: typeof renderDiagrams = renderDiagrams, box: (text: string, bad?: boolean) => Promise<Picture> = drawBox) {
  const done = new Map<string, Diagram | { why: string }>(); // 使った順に並ぶ
  let before: { code: string; shown: Diagram }[] = []; // 前に見せた図。描いている間は、これを見せ続ける
  let unread = ""; // 図を描く部品を読み込めなかった理由
  let tail: Promise<void> = Promise.resolve(), took = 0, warm = false;
  const key = (code: string, theme: Settings) => JSON.stringify([theme, code]);

  return {
    /** まだ描いていない図を、順に描く。live が false になったら、残りはやめる */
    draw(sources: DiagramSource[], theme: Settings, live: () => boolean): Promise<void> {
      const missing = () => sources.filter((s) => !done.has(key(s.code, theme)));
      if (!missing().length) return Promise.resolve();
      return tail = tail.then(async () => {
        if (!live()) return; // 待っている間にいらなくなった
        if (warm) await pause(Math.min(1500, took)); // 描くのに時間のかかる図は、直す手が止まってから描く
        const start = performance.now();
        unread = "";
        for (const s of missing()) {
          if (!live()) return;
          if (done.has(key(s.code, theme))) continue; // 同じ図が2つあるとき
          try { done.set(key(s.code, theme), (await render([s], theme))[0]!); }
          catch (e) {
            const why = /^\d+ 行目の Mermaid を図にできません: ([^]*)$/.exec((e as Error).message)?.[1];
            if (why === undefined) { console.error(e); unread = "図を描く部品を読み込めません。通信を確かめて、ページを再読み込みしてください"; return; }
            done.set(key(s.code, theme), { why });
          }
        }
        if (warm) took = performance.now() - start; // 最初は部品の読み込みが入るので、数えない
        warm = true;
      });
    },
    /** いま見せられる図を、原稿の順に返す */
    async take(sources: DiagramSource[], theme: Settings): Promise<Taken> {
      const broken: string[] = [], codes = new Set(sources.map((s) => s.code));
      let waiting = false;
      const stand = async (code: string, text: string, bad = false): Promise<Diagram> => { const title = titleOf(code); return { ...await box(text, bad), title, alt: text }; };
      const fail = (code: string, text: string) => { if (!broken.includes(text)) broken.push(text); return stand(code, text, true); };
      const diagrams: Diagram[] = [];
      for (const [i, { code, line }] of sources.entries()) {
        const k = key(code, theme), made = done.get(k);
        if (made) { done.delete(k); done.set(k, made); }
        if (made && !("why" in made)) { diagrams.push(made); continue; }
        if (made) { diagrams.push(await fail(code, `${line} 行目の Mermaid を図にできません: ${made.why}`)); continue; }
        if (unread) { diagrams.push(await fail(code, unread)); continue; }
        waiting = true;
        const old = before.find((b) => b.code === code) ?? (before[i] && !codes.has(before[i].code) ? before[i] : undefined);
        diagrams.push(old?.shown ?? await stand(code, "図を描いています…"));
      }
      before = sources.map(({ code }, i) => ({ code, shown: diagrams[i]! }));
      for (const k of done.keys()) { if (done.size <= codes.size + SPARE) break; done.delete(k); }
      return { diagrams, waiting, broken };
    },
    /** ほかの原稿に移るときに、前の図を見せないようにする */
    forget(): void { before = []; done.clear(); },
  };
}

// ---- 代わりの枠

async function drawBox(text: string, bad = false): Promise<Picture> {
  const width = bad ? 640 : 480, k = 2, step = 22, lines = bad ? fold(text, 60).slice(0, 12) : [text];
  const height = bad ? lines.length * step + 36 : 180, canvas = document.createElement("canvas");
  canvas.width = width * k; canvas.height = height * k;
  const g = canvas.getContext("2d")!;
  g.scale(k, k);
  g.fillStyle = bad ? "#fff4f2" : "#f2f4f6"; g.fillRect(0, 0, width, height);
  g.strokeStyle = bad ? "#b52c1f" : "#8a98a5"; g.setLineDash(bad ? [] : [6, 4]); g.strokeRect(1, 1, width - 2, height - 2);
  g.fillStyle = bad ? "#b52c1f" : "#4f6272"; g.textBaseline = "middle"; g.textAlign = bad ? "left" : "center";
  lines.forEach((line, i) => {
    g.font = bad && i ? "15px monospace" : "16px sans-serif";
    g.fillText(line, bad ? 18 : width / 2, bad ? 18 + step * (i + 0.5) : height / 2, width - 36);
  });
  const blob = await new Promise<Blob | null>((ok) => canvas.toBlob(ok));
  if (!blob) throw new Error("図の枠を描けません");
  return { data: new Uint8Array(await blob.arrayBuffer()), width, height };
}
/** 半角 width 文字の幅で折り返す */
export function fold(text: string, width: number): string[] {
  return text.replace(/図にできません: /, "図にできません\n").split("\n").flatMap((line) => {
    const out: string[] = [];
    let row = "", n = 0;
    for (const c of line) {
      const w = c.charCodeAt(0) < 0x2000 ? 1 : 2;
      if (n + w > width) { out.push(row); row = ""; n = 0; }
      row += c; n += w;
    }
    return [...out, row];
  });
}

// ---- 画像。ファイルは開けないので、枠だけを見せる

const images = new Map<string, Promise<Picture>>();
export async function imageBox(path: string): Promise<Uint8Array> {
  const text = `画像 ${path.replace(/^.*[\\/]/, "")}`;
  let made = images.get(text);
  if (!made) images.set(text, made = drawBox(text));
  return (await made).data;
}
/** 原稿に画像があるか */
export const hasImages = (text: string): boolean => /!\[[^\]]*\]\(/.test(text);
