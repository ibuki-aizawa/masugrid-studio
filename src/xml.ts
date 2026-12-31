// xlsx の中身を読むための、小さな XML の読み取り。接頭辞は無視する。
// masugrid の src/template.ts にあるものと同じ考え方。あちらは外に出していないので、ここにも置く。

export interface Node { tag: string; attrs: Record<string, string>; kids: Node[]; text: string }

const ENT: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
const decode = (s: string) => s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (m, x?: string, d?: string, n?: string) =>
  x ? String.fromCodePoint(parseInt(x, 16)) : d ? String.fromCodePoint(Number(d)) : ENT[n!] ?? m);

export function parseXml(xml: string): Node {
  const root: Node = { tag: "", attrs: {}, kids: [], text: "" };
  const stack = [root];
  for (const m of xml.matchAll(/<!--[\s\S]*?-->|<[?!][^>]*>|<\/[^>]+>|<([^\s/>]+)((?:\s+[^\s=]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|[^<]+/g)) {
    const top = stack.at(-1)!;
    if (m[1]) {
      const node: Node = { tag: m[1].replace(/^.*:/, ""), attrs: {}, kids: [], text: "" };
      for (const a of m[2]!.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) node.attrs[a[1]!] = decode(a[2] ?? a[3] ?? "");
      top.kids.push(node);
      if (!m[3]) stack.push(node);
    } else if (m[0].startsWith("</")) { if (stack.length > 1) stack.pop(); }
    else if (!m[0].startsWith("<")) top.text += decode(m[0]);
  }
  return root;
}

export const kid = (n: Node | undefined, ...path: string[]): Node | undefined =>
  path.reduce<Node | undefined>((x, tag) => x?.kids.find((k) => k.tag === tag), n);
export const kids = (n: Node | undefined, tag: string): Node[] => n?.kids.filter((k) => k.tag === tag) ?? [];
export function* deep(n: Node | undefined, tag: string): Generator<Node> {
  for (const k of n?.kids ?? []) { if (k.tag === tag) yield k; yield* deep(k, tag); }
}
/** r:id のような、ほかの部品への参照 */
export const relId = (n: Node, name: "id" | "embed") =>
  Object.entries(n.attrs).find(([k]) => k.endsWith(`:${name}`) && !k.startsWith("xmlns"))?.[1] ?? "";
