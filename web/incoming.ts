// 選んだファイルと、ドロップされたファイルやフォルダーを、種類ごとに分ける。
export interface Sorted { texts: File[]; images: File[]; zips: File[]; books: File[]; others: File[] }

const TEXT = /\.(?:md|markdown|mkd|txt)$/i, IMAGE = /\.(?:png|jpe?g|gif|svg|webp|bmp|avif)$/i;
export function sort(files: File[]): Sorted {
  const out: Sorted = { texts: [], images: [], zips: [], books: [], others: [] };
  for (const f of files) (TEXT.test(f.name) ? out.texts : IMAGE.test(f.name) || f.type.startsWith("image/") ? out.images : /\.zip$/i.test(f.name) ? out.zips : /\.xls[xm]$/i.test(f.name) ? out.books : out.others).push(f);
  return out;
}

const MOST = 300;
/** ドロップされたもの。フォルダーなら、中のファイルも集める。イベントの中で、すぐに呼ぶ */
export async function dropped(data: DataTransfer): Promise<File[]> {
  const entries = [...data.items].map((i) => i.webkitGetAsEntry?.()).filter((e) => e !== null && e !== undefined), plain = [...data.files];
  if (!entries.some((e) => e.isDirectory)) return plain;
  const out: File[] = [];
  const walk = async (e: FileSystemEntry): Promise<void> => {
    if (out.length >= MOST || /^(?:\.|node_modules$|__MACOSX$)/.test(e.name)) return;
    if (e.isFile) { await new Promise<void>((ok) => (e as FileSystemFileEntry).file((f) => { out.push(f); ok(); }, () => ok())); return; }
    const reader = (e as FileSystemDirectoryEntry).createReader();
    for (;;) { // 一度に全部は返らない
      const some = await new Promise<FileSystemEntry[]>((ok) => reader.readEntries(ok, () => ok([])));
      if (!some.length) return;
      for (const x of some.sort((a, b) => Number(a.isDirectory) - Number(b.isDirectory) || a.name.localeCompare(b.name))) await walk(x);
    }
  };
  for (const e of entries) await walk(e);
  return out;
}
