// 差し込みの項目。様式に書かれた見出しの言葉から、どの項目を入れるマスかを決める。

export interface Key { key: string; label: string; example: string; words?: RegExp }

/** 上にあるものほど先に試す。example は、見本の原稿に入れる値 */
export const KEYS: Key[] = [
  { key: "subtitle", label: "副題", example: "基本設計書", words: /^(副題|サブタイトル)$/ },
  { key: "document_id", label: "文書番号", example: "DOC-001", words: /^(文書|ドキュメント|資料|管理|設計書|書類)(番号|ID|NO|コード)$/ },
  { key: "title", label: "文書名", example: "備品貸出管理システム 基本設計書", words: /^((文書|ドキュメント|資料|設計書|成果物|仕様書|書類)(名|名称|タイトル)?|表題|題名|タイトル|件名)$/ },
  { key: "subsystem", label: "サブシステム名", example: "貸出管理", words: /^サブシステム(名|名称)?$/ },
  { key: "subsystem_id", label: "サブシステム ID", example: "A01", words: /^サブシステム(ID|コード)$/ },
  { key: "system", label: "システム名", example: "備品貸出管理システム", words: /^システム(名|名称)?$/ },
  { key: "project", label: "プロジェクト名", example: "備品管理の見直し", words: /^(PJ|プロジェクト|案件|業務)(名|名称)?$/ },
  { key: "function", label: "機能名", example: "貸出の申請", words: /^機能(名|名称)$/ },
  { key: "function_id", label: "機能 ID", example: "F-01", words: /^機能(ID|コード)$/ },
  { key: "transaction", label: "取引名", example: "貸出申請", words: /^取引(名|名称)$/ },
  { key: "transaction_id", label: "取引 ID", example: "T-01", words: /^取引(ID|コード)$/ },
  { key: "version", label: "版", example: "1.0", words: /^(版|版数|バージョン|VER|VERSION|REV|改訂番号)$/ },
  { key: "updated", label: "更新日", example: "2027/01/20", words: /^(最終)?(更新|改訂|変更|改定)(年月)?日$/ },
  { key: "date", label: "作成日", example: "2027/01/10", words: /^((作成|発行|初版|制定|提出)?(年月)?日付?|DATE)$/ },
  { key: "updater", label: "更新者", example: "山田 花子", words: /^(最終)?(更新|改訂|変更|改定)者?名?$/ },
  { key: "author", label: "作成者", example: "佐藤 一郎", words: /^((作成|担当|記入|執筆|起票)者?名?|AUTHOR)$/ },
  { key: "approver", label: "承認者", example: "鈴木 次郎", words: /^承認者?名?$/ },
  { key: "reviewer", label: "確認者", example: "田中 三郎", words: /^(審査|確認|検印|査閲|レビュー)者?名?$/ },
  { key: "client", label: "お客様名", example: "架空商事株式会社", words: /^(顧客|お?客様|得意先|発注者|納入先)(名|名称)?$/ },
  { key: "company", label: "会社名", example: "架空システム株式会社", words: /^(会社|貴社|社)名$/ },
  { key: "department", label: "部門名", example: "開発部", words: /^(部門|部署|所属)(名|名称)?$/ },
  { key: "sheet", label: "シート名", example: "", words: /^シート(名|名称)$/ },
];

/** 見出しに付く飾りを除き、全角の英数字をそろえる */
export const normalize = (s: string) => s.normalize("NFKC").toUpperCase().replace(/[\s:：.．・*※【】\[\]〔〕()<>＜＞「」『』]/g, "");

export function keyOf(label: string): string | undefined {
  const s = normalize(label);
  return s.length > 12 ? undefined : KEYS.find((k) => k.words!.test(s))?.key;
}

export const labelOf = (key: string) => KEYS.find((k) => k.key === key)?.label ?? key;
export const exampleOf = (key: string) => KEYS.find((k) => k.key === key)?.example ?? labelOf(key);

/** 文字の中の差し込みを、出てくる順に取り出す */
export const used = (text: string) => [...text.matchAll(/\{\{\s*([\w.-]+)\s*\}\}/g)].map((m) => m[1]!);
