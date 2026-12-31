// 見本の様式 examples/form.xlsx を作る。架空の会社の、記入済みの画面設計書。
// お客様の様式によくある、テキストボックスの表題、ほかのシートを指す数式、列の多い変更履歴を入れてある。
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { writeFileSync } from "node:fs";
import { esc, ref, writeXlsx, type Border, type Cell, type Edge, type SheetData, type Style } from "../masugrid/src/xlsx.ts";

const FONT = "ＭＳ Ｐゴシック", GREEN = "E2EFDA", DARK = "375623", COLS = 40, W = 20, H = 20;
const thin: Edge = { line: "thin", color: "000000" }, medium: Edge = { line: "medium", color: DARK };
const box: Border = { left: thin, right: thin, top: thin, bottom: thin };
const head: Style = { fill: GREEN, border: box, h: "center" }, body: Style = { border: box };

interface Text { x: number; y: number; width: number; height: number; text: string; size: number; bold?: boolean; line?: string; fill?: string }
interface Page { sheet: SheetData; formulas: Record<string, string>; texts: Text[] }

function page(name: string, rows: number, titleRows: number): Page {
  return {
    formulas: {}, texts: [],
    sheet: {
      name, rowCount: rows, cells: new Map(), merges: [], pictures: [], links: [], breaks: [], firstPage: 1, footer: titleRows ? "&C&P / &N" : undefined,
      layout: { columns: COLS, cellW: W, cellH: H, titleRows, gridlines: false, orientation: "landscape", paper: 9, margins: { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6 } },
    },
  };
}
function put(p: Page, row: number, col: number, cols: number, value: string, style: Style = {}, { rows = 1, formula = "" } = {}): void {
  for (let y = 0; y < rows; y++) for (let x = 0; x < cols; x++) {
    const b = style.border;
    const border: Border = { ...(x === 0 && { left: b?.left }), ...(y === 0 && { top: b?.top }), ...(x === cols - 1 && { right: b?.right }), ...(y === rows - 1 && { bottom: b?.bottom }) };
    p.sheet.cells.set(`${row + y},${col + x}`, { style: { ...style, border } } satisfies Cell);
  }
  p.sheet.cells.get(`${row},${col}`)!.value = value;
  if (rows > 1 || cols > 1) p.sheet.merges.push({ row, col, rows, cols });
  if (formula) p.formulas[ref(row, col)] = formula;
}

// ---- 表紙
const cover = page("表紙", 32, 0);
put(cover, 2, 28, 4, "承認", head); put(cover, 2, 32, 4, "確認", head); put(cover, 2, 36, 3, "作成", head);
put(cover, 3, 28, 4, "", body, { rows: 3 }); put(cover, 3, 32, 4, "", body, { rows: 3 }); put(cover, 3, 36, 3, "", body, { rows: 3 });
cover.texts.push(
  { x: 120, y: 160, width: 560, height: 140, text: "倉庫管理システム更改\n画面設計書\n入出庫管理", size: 20, bold: true, line: DARK, fill: "F4F9F1" },
  { x: 40, y: 20, width: 140, height: 32, text: "社外秘", size: 12, bold: true, line: "C00000" },
);
const list: [string, string][] = [["文書番号", "WMS-SD-012"], ["版数", "1.2"], ["作成日", "2026/10/05"], ["更新日", "2026/12/18"], ["作成者", "佐藤 一郎"]];
list.forEach(([label, value], i) => { put(cover, 18 + i, 12, 5, label, head); put(cover, 18 + i, 17, 11, value, body); });
put(cover, 27, 8, 24, "架空工業株式会社", { h: "center", font: { size: 14 } });
put(cover, 28, 8, 24, "情報システム部", { h: "center", font: { size: 12 } });

/** 毎ページの上に付く枠。値は表紙のマスを指す */
function frame(p: Page): void {
  put(p, 0, 0, 5, "プロジェクト名", head); put(p, 0, 5, 13, "倉庫管理システム更改", body);
  put(p, 1, 0, 5, "サブシステム名", head); put(p, 1, 5, 13, "入出庫管理", body);
  put(p, 0, 18, 4, "文書名", head, { rows: 2 }); put(p, 0, 22, 8, "画面設計書", body, { rows: 2 });
  put(p, 0, 30, 4, "文書番号", head); put(p, 0, 34, 6, "WMS-SD-012", body, { formula: "表紙!R19" });
  put(p, 1, 30, 4, "更新日", head); put(p, 1, 34, 6, "2026/12/18", body, { formula: "表紙!R22" });
}

// ---- 変更履歴
const history = page("変更履歴", 34, 3);
frame(history);
put(history, 3, 0, COLS, "変更履歴", { h: "center", font: { size: 14, bold: true } });
const columns: [string, number, Style["h"]][] = [["No.", 2, "center"], ["版数", 3, "center"], ["変更日", 5, "center"], ["区分", 3, "center"], ["変更箇所", 7, "left"], ["変更内容", 15, "left"], ["担当者", 5, "center"]];
const rows = [["1", "1.0", "2026/10/05", "新規", "全体", "新しく作成", "佐藤"], ["2", "1.1", "2026/11/12", "変更", "2.1 検索条件", "倉庫の条件を足した", "佐藤"], ["3", "1.2", "2026/12/18", "変更", "2.2 一覧", "並び順を変えた", "山田"]];
let at = 0;
columns.forEach(([label, cols, h], i) => {
  put(history, 5, at, cols, label, head);
  for (let r = 0; r < 22; r++) put(history, 6 + r, at, cols, rows[r]?.[i] ?? "", { ...body, h });
  at += cols;
});

// ---- 本文
const main = page("本文", 34, 3);
frame(main);
const h1: Style = { font: { size: 12, bold: true, color: DARK }, border: { bottom: medium } }, h2: Style = { font: { size: 11, bold: true } }, h3: Style = { font: { size: 10, bold: true } };
put(main, 4, 1, 38, "1. 画面の概要", h1);
put(main, 6, 2, 37, "入庫と出庫の予定を検索し、実績を登録する画面。");
put(main, 8, 1, 38, "2. 画面の項目", h1);
put(main, 10, 2, 37, "2.1 検索条件", h2);
const table: [string, number][] = [["No.", 2], ["項目名", 8], ["型", 5], ["桁", 3], ["説明", 18]];
const items = [["1", "倉庫", "選択", "", "担当の倉庫を最初に選んでおく"], ["2", "品番", "文字", "20", "前方一致で探す"], ["3", "予定日", "日付", "", "開始日と終了日で範囲を指定する"]];
at = 2;
table.forEach(([label, cols], i) => {
  put(main, 12, at, cols, label, head);
  items.forEach((r, n) => put(main, 13 + n, at, cols, r[i]!, i === 0 || i === 3 ? { ...body, h: "center" } : body));
  at += cols;
});
put(main, 17, 2, 37, "2.2 一覧", h2);
put(main, 19, 3, 36, "2.2.1 並び順", h3);
put(main, 20, 3, 36, "予定日の古い順に並べ、同じ日は品番の順にする。");

// ---- 数式とテキストボックスを足して書き出す
const pages = [cover, history, main];
const files = unzipSync(writeXlsx(pages.map((p) => p.sheet), { font: { name: FONT, size: 10, color: "000000" }, title: "画面設計書の様式(見本)", author: "" }));
const EMU = 9525;
const shape = (t: Text, i: number) => `<xdr:absoluteAnchor><xdr:pos x="${t.x * EMU}" y="${t.y * EMU}"/><xdr:ext cx="${t.width * EMU}" cy="${t.height * EMU}"/><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${i + 2}" name="テキスト ${i + 1}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>` +
  `<xdr:spPr><a:xfrm><a:off x="${t.x * EMU}" y="${t.y * EMU}"/><a:ext cx="${t.width * EMU}" cy="${t.height * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${t.fill ? `<a:solidFill><a:srgbClr val="${t.fill}"/></a:solidFill>` : "<a:noFill/>"}<a:ln w="19050">${t.line ? `<a:solidFill><a:srgbClr val="${t.line}"/></a:solidFill>` : "<a:noFill/>"}</a:ln></xdr:spPr>` +
  `<xdr:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/>${t.text.split("\n").map((l) => `<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ja-JP" sz="${t.size * 100}" b="${t.bold ? 1 : 0}"><a:solidFill><a:srgbClr val="${t.line === "C00000" ? "C00000" : "000000"}"/></a:solidFill><a:latin typeface="${FONT}"/><a:ea typeface="${FONT}"/></a:rPr><a:t>${esc(l)}</a:t></a:r></a:p>`).join("")}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`;
pages.forEach((p, i) => {
  const path = `xl/worksheets/sheet${i + 1}.xml`;
  let xml = strFromU8(files[path]!);
  for (const [cell, formula] of Object.entries(p.formulas)) {
    const [row, col] = [Number(/\d+/.exec(cell)![0]) - 1, [...p.sheet.cells].find(([k]) => { const [r, c] = k.split(",").map(Number) as [number, number]; return ref(r, c) === cell; })!];
    const text = String(col[1].value);
    const next = xml.replace(new RegExp(`<c r="${cell}"( s="\\d+")? t="s"><v>\\d+</v></c>`), (_, s = "") => `<c r="${cell}"${s} t="str"><f>${esc(formula)}</f><v>${esc(text)}</v></c>`);
    if (next === xml) throw new Error(`${p.sheet.name} ${cell} (${row}) に数式を入れられません`);
    xml = next;
  }
  if (p.texts.length) {
    const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    files["xl/drawings/drawing1.xml"] = strToU8(`${HEAD}<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${p.texts.map(shape).join("")}</xdr:wsDr>`);
    files[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] = strToU8(`${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${OFFICE}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`);
    files["[Content_Types].xml"] = strToU8(strFromU8(files["[Content_Types].xml"]!).replace("</Types>", '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'));
    xml = xml.replace("</worksheet>", `<drawing xmlns:r="${OFFICE}" r:id="rId1"/></worksheet>`);
  }
  files[path] = strToU8(xml);
});
const { "[Content_Types].xml": types, ...rest } = files;
writeFileSync(new URL("../examples/form.xlsx", import.meta.url), zipSync({ "[Content_Types].xml": types!, ...rest }, { mtime: new Date("2026-12-31T00:00:00Z") }));
