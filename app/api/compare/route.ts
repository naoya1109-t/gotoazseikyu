import { NextRequest, NextResponse } from "next/server";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import iconv from "iconv-lite";

export const runtime = "nodejs";
export const maxDuration = 60;

// CSVバッファのエンコーディングを判定してデコード
function decodeCsvBuffer(buffer: Buffer): string {
  if (buffer[0] === 0xef && buffer[1] === 0xbb && buffer[2] === 0xbf) {
    return buffer.subarray(3).toString("utf-8");
  }
  const utf8 = buffer.toString("utf-8");
  if (!utf8.includes("�")) return utf8;
  return iconv.decode(buffer, "shift_jis");
}

// 値を文字列に正規化（数値の場合は整数表記に統一）
function normalizeVal(value: unknown): string {
  if (value === null || value === undefined || value === "") return "";
  if (typeof value === "number") {
    return Number.isInteger(value) ? String(value) : String(Math.round(value * 1e10) / 1e10).replace(/\.?0+$/, "");
  }
  if (value instanceof Date) {
    return value.toISOString();
  }
  return String(value).trim();
}

// CSV AE列の消費税率を Excel I列の課税区分コードに変換
// 10% → 5, 8% → 4, 0% → 1
// 小数表記(0.1, 0.08)・%表記("10%")にも対応
function taxRateToKazeiKubun(value: unknown): string {
  const raw = normalizeVal(value).replace(/%/g, "").trim();
  if (!raw) return "1";
  const num = parseFloat(raw);
  if (isNaN(num)) return raw;
  // 小数(0.1=10%, 0.08=8%)と整数(10, 8, 0)の両方に対応
  const pct = num > 1 ? num : Math.round(num * 100);
  if (pct === 10) return "5";
  if (pct === 8) return "4";
  if (pct === 0) return "1";
  return raw;
}

// ハイフンを全て除去し、純粋な数字列は先頭ゼロも除去して文字列/数値の表記を統一
function removeHyphens(value: unknown): string {
  const str = normalizeVal(value).replace(/-/g, "");
  if (/^\d+$/.test(str)) return String(parseInt(str, 10));
  return str;
}

// Excel J列から個別の発注伝票№リストを抽出（複数値対応）
// カンマ・セミコロン・スラッシュ・スペース・改行を区切り文字として分割
function splitOrderNos(value: unknown): string[] {
  const str = normalizeVal(value);
  if (!str) return [""];
  const parts = str.split(/[,;/\s\n\r]+/).map((v) => v.trim()).filter((v) => v.length > 0);
  return parts.length > 0 ? parts : [""];
}

// ExcelJSシートへデータを書き込み（マッチ行はA列を黄色着色）
function fillSheet(
  ws: ExcelJS.Worksheet,
  rows: unknown[][],
  matchedRows: Set<number>
) {
  const yellowFill: ExcelJS.Fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFFFFF00" }, // 黄色
  };

  for (let i = 0; i < rows.length; i++) {
    const rowData = rows[i].map((cell) => {
      if (cell instanceof Date) return cell;
      if (typeof cell === "number" || typeof cell === "string" || typeof cell === "boolean") return cell;
      return cell === null || cell === undefined ? "" : String(cell);
    });

    const row = ws.addRow(rowData);

    if (matchedRows.has(i)) {
      row.getCell(1).fill = yellowFill;
    }
  }
}

export async function POST(request: NextRequest) {
  try {
    const formData = await request.formData();
    const csvFile = formData.get("csv") as File | null;
    const excelFile = formData.get("excel") as File | null;

    if (!csvFile || !excelFile) {
      return NextResponse.json({ error: "CSVとExcelファイルの両方が必要です" }, { status: 400 });
    }

    // --- CSVの読み込み ---
    const csvBuffer = Buffer.from(await csvFile.arrayBuffer());
    const csvText = decodeCsvBuffer(csvBuffer);

    const csvWb = XLSX.read(csvText, { type: "string", cellDates: true });
    const csvWs = csvWb.Sheets[csvWb.SheetNames[0]];
    const csvRows = XLSX.utils.sheet_to_json<unknown[]>(csvWs, {
      header: 1,
      defval: "",
      raw: true,
    }) as unknown[][];

    // --- Excelの読み込み ---
    const excelBuffer = Buffer.from(await excelFile.arrayBuffer());
    const excelWb = XLSX.read(excelBuffer, { type: "buffer", cellDates: true });
    const excelWs = excelWb.Sheets[excelWb.SheetNames[0]];
    const excelRows = XLSX.utils.sheet_to_json<unknown[]>(excelWs, {
      header: 1,
      defval: "",
      raw: true,
    }) as unknown[][];

    // --- 突合処理 ---
    // CSV列インデックス(0始まり): I=8, M=12, W=22, Y=24, AC=28, AE=30
    // Excel列インデックス(0始まり): B=1, D=3, G=6, H=7, I=8, J=9
    //
    // キープレフィックス:
    //   "J:" → CSV M列(発注伝票№) vs Excel J列(客先注文番号)  ※M列≠0の通常ケース
    //   "B:" → CSV I列(納品伝票№ ハイフン除去) vs Excel B列(伝票番号)  ※M列=0のフォールバック

    type ExcelKey = string;
    const excelKeyToRows = new Map<ExcelKey, number[]>();

    for (let ei = 0; ei < excelRows.length; ei++) {
      const row = excelRows[ei];
      const d = normalizeVal(row[3]); // D列: 商品CD
      const g = normalizeVal(row[6]); // G列: 受注数量
      const h = normalizeVal(row[7]); // H列: 販売単価
      const i = normalizeVal(row[8]); // I列: 課税区分

      // J列キー（M列≠0の通常ケース）: J列は複数値を含む場合があるため個別に分割
      const jValues = splitOrderNos(row[9]); // J列: 客先注文番号
      for (const jVal of jValues) {
        const key: ExcelKey = `J:${jVal}|${d}|${g}|${h}|${i}`;
        if (!excelKeyToRows.has(key)) excelKeyToRows.set(key, []);
        excelKeyToRows.get(key)!.push(ei);
      }

      // B列キー（M列=0のフォールバックケース）: 両辺からハイフンを除去して比較
      const b = removeHyphens(row[1]); // B列: 伝票番号（ハイフン除去）
      const keyB: ExcelKey = `B:${b}|${d}|${g}|${h}|${i}`;
      if (!excelKeyToRows.has(keyB)) excelKeyToRows.set(keyB, []);
      excelKeyToRows.get(keyB)!.push(ei);
    }

    const matchedCsvRows = new Set<number>();
    const matchedExcelRows = new Set<number>();

    for (let ci = 1; ci < csvRows.length; ci++) {
      // ヘッダー行(index=0)はスキップ
      const row = csvRows[ci];
      const csvM  = normalizeVal(row[12]);        // M列: 発注伝票№
      const csvAC = normalizeVal(row[28]);        // AC列: ＪＡＮコード
      const csvW  = normalizeVal(row[22]);        // W列: 数量
      const csvY  = normalizeVal(row[24]);        // Y列: 仕入単価
      const csvAE = taxRateToKazeiKubun(row[30]); // AE列: 消費税率 → 課税区分コードに変換

      if (!csvM && !csvAC && !csvW && !csvY) continue;

      let key: ExcelKey;
      if (csvM === "0") {
        // M列=0: I列のハイフンを除いた値でB列と比較
        const csvI = removeHyphens(row[8]); // I列: 納品伝票№（ハイフン除去）
        key = `B:${csvI}|${csvAC}|${csvW}|${csvY}|${csvAE}`;
      } else {
        key = `J:${csvM}|${csvAC}|${csvW}|${csvY}|${csvAE}`;
      }

      const matched = excelKeyToRows.get(key);
      if (matched && matched.length > 0) {
        matchedCsvRows.add(ci);
        for (const ei of matched) matchedExcelRows.add(ei);
      }
    }

    // --- 出力Excelの作成 ---
    const outputWorkbook = new ExcelJS.Workbook();
    outputWorkbook.creator = "突合ツール";
    outputWorkbook.created = new Date();

    const csvSheet = outputWorkbook.addWorksheet("CSV");
    fillSheet(csvSheet, csvRows, matchedCsvRows);

    const excelSheet = outputWorkbook.addWorksheet("Excel");
    fillSheet(excelSheet, excelRows, matchedExcelRows);

    // --- デバッグシート: M=0行の比較値を可視化 ---
    const debugSheet = outputWorkbook.addWorksheet("デバッグ(M=0比較)");
    debugSheet.addRow([
      "種別", "行番号(1始まり)",
      "I列/B列 元の値(型)", "I列/B列 処理後",
      "AC列/D列", "W列/G列", "Y列/H列", "AE→税/I列",
      "生成キー", "マッチ",
    ]);
    debugSheet.getRow(1).font = { bold: true };

    // CSV側: M列=0の行
    for (let ci = 1; ci < csvRows.length; ci++) {
      const row = csvRows[ci];
      const csvM = normalizeVal(row[12]);
      if (csvM !== "0") continue;
      const iRaw = row[8];
      const iProcessed = removeHyphens(iRaw);
      const csvAC = normalizeVal(row[28]);
      const csvW  = normalizeVal(row[22]);
      const csvY  = normalizeVal(row[24]);
      const csvAE = taxRateToKazeiKubun(row[30]);
      const key = `B:${iProcessed}|${csvAC}|${csvW}|${csvY}|${csvAE}`;
      debugSheet.addRow([
        "CSV(M=0)", ci + 1,
        `${String(iRaw)}(${typeof iRaw})`, iProcessed,
        csvAC, csvW, csvY, csvAE,
        key, matchedCsvRows.has(ci) ? "○" : "×",
      ]);
    }

    // Excel側: 全行のB列処理値
    debugSheet.addRow([]);
    debugSheet.addRow(["--- Excel側 B列 ---"]);
    for (let ei = 0; ei < excelRows.length; ei++) {
      const row = excelRows[ei];
      const bRaw = row[1];
      if (bRaw === "" || bRaw === null || bRaw === undefined) continue;
      const bProcessed = removeHyphens(bRaw);
      const d = normalizeVal(row[3]);
      const g = normalizeVal(row[6]);
      const h = normalizeVal(row[7]);
      const iVal = normalizeVal(row[8]);
      const key = `B:${bProcessed}|${d}|${g}|${h}|${iVal}`;
      debugSheet.addRow([
        "Excel(B列)", ei + 1,
        `${String(bRaw)}(${typeof bRaw})`, bProcessed,
        d, g, h, iVal,
        key, matchedExcelRows.has(ei) ? "○" : "",
      ]);
    }

    const outputBuffer = await outputWorkbook.xlsx.writeBuffer();

    return new NextResponse(outputBuffer, {
      status: 200,
      headers: {
        "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Content-Disposition": "attachment; filename*=UTF-8''%E7%AA%81%E5%90%88%E7%B5%90%E6%9E%9C.xlsx",
        "X-Matched-CSV": String(matchedCsvRows.size),
        "X-Matched-Excel": String(matchedExcelRows.size),
      },
    });
  } catch (err) {
    console.error("Compare error:", err);
    const message = err instanceof Error ? err.message : "不明なエラー";
    return NextResponse.json({ error: `処理中にエラーが発生しました: ${message}` }, { status: 500 });
  }
}
