// 作りかけを、このブラウザーの中(IndexedDB)に置く。どこにも送らない。
// 同じ github.io のほかのページと置き場所を分け合うので、名前は masugrid-studio にする。
import type { Draft } from "../src/draft.ts";
import type { Form } from "../src/read.ts";

/** 一覧に出す分。mark は書いたたびに変わる印で、別のタブが先に書いたかを見分ける */
export interface Entry { id: string; name: string; source: string; at: number; mark: string }
type Work = Omit<Draft, "form">;

const NAME = "masugrid-studio";
// 一覧、決めごと、様式を分けて置く。様式は大きくなりやすく、めったに変わらないので、変わったときだけ書く
const STORES = ["list", "work", "form"] as const;

let opened: Promise<IDBDatabase> | undefined;
function open(): Promise<IDBDatabase> {
  return opened ??= new Promise<IDBDatabase>((ok, no) => {
    const timer = setTimeout(() => no(new Error("timeout")), 5000); // 返事をしないブラウザーがある
    const r = indexedDB.open(NAME, 1);
    r.onupgradeneeded = () => { for (const s of STORES) r.result.createObjectStore(s); };
    r.onerror = () => no(r.error);
    r.onsuccess = () => {
      const db = r.result, forget = () => { opened = undefined; };
      db.onversionchange = () => { db.close(); forget(); };
      db.onclose = forget; // サイトのデータを消されたとき
      ok(db);
    };
    r.addEventListener("success", () => clearTimeout(timer));
    r.addEventListener("error", () => clearTimeout(timer));
  }).catch((e: unknown) => { opened = undefined; throw e; });
}
const result = <T>(r: IDBRequest<T>) => new Promise<T>((ok, no) => { r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
const done = (tx: IDBTransaction) => new Promise<void>((ok, no) => { tx.oncomplete = () => ok(); tx.onabort = () => no(tx.error ?? new Error("abort")); });

export async function list(): Promise<Entry[]> {
  const all = await result((await open()).transaction("list").objectStore("list").getAll()) as Entry[];
  return all.sort((a, b) => b.at - a.at);
}

export async function load(id: string): Promise<{ entry: Entry; draft: Draft } | undefined> {
  const tx = (await open()).transaction(STORES), get = (s: (typeof STORES)[number]) => result(tx.objectStore(s).get(id));
  const [entry, work, form] = await Promise.all([get("list"), get("work"), get("form")]) as [Entry | undefined, Work | undefined, Form | undefined];
  return entry && work && form && { entry, draft: { ...work, form } };
}

export const newId = () => `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;

/** 書く。前に書いた印(mark)と違っていれば、別のタブが書いた分を残して、新しい作りかけにする */
export async function put(id: string, { form, ...work }: Draft, mark: string | undefined, sameForm: boolean): Promise<{ entry: Entry; apart: boolean }> {
  const tx = (await open()).transaction(STORES, "readwrite"), end = done(tx);
  end.catch(() => {}); // 下で受け取る前に失敗しても、エラーを二重に出さない
  const old = await result(tx.objectStore("list").get(id)) as Entry | undefined, apart = old !== undefined && old.mark !== mark;
  const entry: Entry = { id: apart ? newId() : id, name: work.plan.name, source: work.source, at: Date.now(), mark: newId() };
  try {
    tx.objectStore("list").put(entry, entry.id);
    tx.objectStore("work").put(work, entry.id);
    if (!sameForm || !old || apart) tx.objectStore("form").put(form, entry.id);
  } catch (e) { tx.abort(); throw e; }
  await end;
  return { entry, apart };
}

export async function drop(id: string): Promise<void> {
  const tx = (await open()).transaction(STORES, "readwrite"), end = done(tx);
  for (const s of STORES) tx.objectStore(s).delete(id);
  await end;
}
