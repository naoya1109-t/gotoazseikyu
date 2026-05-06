import { NextRequest, NextResponse } from "next/server";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import iconv from "iconv-lite";

export const runtime = "nodejs";
export const maxDuration = 60;

// CSVバッファのエンコーディングを判定してデコード
function decodeCsvBuffer(buffer: Buffer): string {
  // UTF-8 BOM チェック
  if (buffer[0] === 0xef && buffer[1] === 0xbb && buffer[2] === 0xbf) {
    return buffer.subarray(3).toString("utf-8");
  }
  // UTF-8 試行
  const utf8 = buffer.toString("utf-8");
  if (!utf8.includes("�")) return utf8;
  // Shift-JIS フォールバック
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

// Excel B列用: ハイフンがあればハイフン前まで
function normalizeBColumn(value: unknown): string {
  const str = normalizeVal(value);
  const idx = str.indexOf("-");
  return idx >= 0 ? str.substring(0, idx) : str;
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
      // Date オブジェクトはそのまま渡す（ExcelJSが日付として扱う）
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
      raw: true, // 数値は数値として読み込む（normalizeValで統一）
    }) as unknown[][];

    // --- Excelの読み込み ---
    const excelBuffer = Buffer.from(await excelFile.arrayBuffer());
    const excelWb = XLSX.read(excelBuffer, { type: "buffer", cellDates: true });
    const excelWs = excelWb.Sheets[excelWb.SheetNames[0]];
    const excelRows = XLSX.utils.sheet_to_json<unknown[]>(excelWs, {
      header: 1,
      defval: "",
      raw: true, // 数値は数値として読み込む
    }) as unknown[][];

    // --- 突合処理 ---
    // CSVのインデックス（0始まり）: I=8, W=22, Y=24, AC=28
    // ExcelのインデックスB=1, C=2, F=5, G=6

    // Excelの行をキーにしてインデックスを構築
    // キー: "excelB正規化|excelC|excelF|excelG"
    type ExcelKey = string;
    const excelKeyToRows = new Map<ExcelKey, number[]>();

    for (let ei = 0; ei < excelRows.length; ei++) {
      const row = excelRows[ei];
      const b = normalizeBColumn(row[1]);
      const c = normalizeVal(row[2]);
      const f = normalizeVal(row[5]);
      const g = normalizeVal(row[6]);

      if (!b && !c && !f && !g) continue;

      const key: ExcelKey = `${b}|${c}|${f}|${g}`;
      if (!excelKeyToRows.has(key)) excelKeyToRows.set(key, []);
      excelKeyToRows.get(key)!.push(ei);
    }

    const matchedCsvRows = new Set<number>();
    const matchedExcelRows = new Set<number>();

    for (let ci = 1; ci < csvRows.length; ci++) {
      // ヘッダー行(index=0)はスキップ
      const row = csvRows[ci];
      const csvI = normalizeBColumn(row[8]);   // I列: 納品伝票№（ハイフン前まで）
      const csvAC = normalizeVal(row[28]); // AC列: ＪＡＮコード
      const csvW = normalizeVal(row[22]);  // W列: 数量
      const csvY = normalizeVal(row[24]);  // Y列: 仕入単価

      if (!csvI && !csvAC && !csvW && !csvY) continue;

      const key: ExcelKey = `${csvI}|${csvAC}|${csvW}|${csvY}`;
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
