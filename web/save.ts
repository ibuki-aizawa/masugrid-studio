// ファイルを保存する。claude.ai に置いたページでは、保存の前に見ている人の確認が要る。
interface Downloads { save(file: { filename: string; data: Blob }): Promise<unknown> }
interface Host { use(name: string): Promise<unknown> }

const host = (globalThis as { claude?: Host }).claude;
const downloads = host?.use ? (host.use("downloads") as Promise<Downloads | null>).catch(() => null) : undefined;

export async function save(filename: string, data: Uint8Array | string, type: string): Promise<void> {
  const blob = new Blob([data as BlobPart], { type });
  if (downloads) {
    const api = await downloads;
    if (!api) throw new Error("この画面では保存できません。ブラウザーで開き直してください");
    await api.save({ filename, data: blob });
    return;
  }
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = filename;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
}
