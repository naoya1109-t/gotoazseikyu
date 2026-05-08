"use client";

import { useState, useRef, DragEvent, ChangeEvent } from "react";

type Status = "idle" | "processing" | "success" | "error";

interface FileDropZoneProps {
  label: string;
  accept: string;
  file: File | null;
  onFile: (file: File) => void;
  hint: string;
}

function FileDropZone({ label, accept, file, onFile, hint }: FileDropZoneProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);

  const handleDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setDragging(false);
    const dropped = e.dataTransfer.files[0];
    if (dropped) onFile(dropped);
  };

  const handleChange = (e: ChangeEvent<HTMLInputElement>) => {
    const selected = e.target.files?.[0];
    if (selected) onFile(selected);
  };

  return (
    <div
      className={`border-2 border-dashed rounded-xl p-8 text-center cursor-pointer transition-colors ${
        dragging ? "border-blue-500 bg-blue-50" : file ? "border-green-500 bg-green-50" : "border-gray-300 bg-white hover:border-blue-400 hover:bg-blue-50"
      }`}
      onClick={() => inputRef.current?.click()}
      onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
      onDragLeave={() => setDragging(false)}
      onDrop={handleDrop}
    >
      <input ref={inputRef} type="file" accept={accept} className="hidden" onChange={handleChange} />
      <div className="mb-2">
        {file ? (
          <svg className="mx-auto h-10 w-10 text-green-500" fill="none" viewBox="0 0 24 24" stroke="currentColor">
            <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z" />
          </svg>
        ) : (
          <svg className="mx-auto h-10 w-10 text-gray-400" fill="none" viewBox="0 0 24 24" stroke="currentColor">
            <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12" />
          </svg>
        )}
      </div>
      <p className="text-sm font-semibold text-gray-700">{label}</p>
      {file ? (
        <p className="mt-1 text-sm text-green-600 font-medium truncate max-w-xs mx-auto">{file.name}</p>
      ) : (
        <p className="mt-1 text-xs text-gray-500">{hint}</p>
      )}
      <p className="mt-2 text-xs text-gray-400">クリックまたはドラッグ&ドロップ</p>
    </div>
  );
}

export default function Home() {
  const [csvFile, setCsvFile] = useState<File | null>(null);
  const [excelFile, setExcelFile] = useState<File | null>(null);
  const [status, setStatus] = useState<Status>("idle");
  const [errorMessage, setErrorMessage] = useState("");
  const [matchCount, setMatchCount] = useState<{ csv: number; excel: number } | null>(null);

  const handleCompare = async () => {
    if (!csvFile || !excelFile) return;

    setStatus("processing");
    setErrorMessage("");
    setMatchCount(null);

    const formData = new FormData();
    formData.append("csv", csvFile);
    formData.append("excel", excelFile);

    try {
      const res = await fetch("/api/compare", { method: "POST", body: formData });

      if (!res.ok) {
        const data = await res.json().catch(() => ({ error: "不明なエラーが発生しました" }));
        throw new Error(data.error || `サーバーエラー (${res.status})`);
      }

      const matchedCsv = Number(res.headers.get("X-Matched-CSV") ?? 0);
      const matchedExcel = Number(res.headers.get("X-Matched-Excel") ?? 0);
      setMatchCount({ csv: matchedCsv, excel: matchedExcel });

      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "突合結果.xlsx";
      a.click();
      URL.revokeObjectURL(url);

      setStatus("success");
    } catch (err) {
      setErrorMessage(err instanceof Error ? err.message : "エラーが発生しました");
      setStatus("error");
    }
  };

  const reset = () => {
    setCsvFile(null);
    setExcelFile(null);
    setStatus("idle");
    setErrorMessage("");
    setMatchCount(null);
  };

  return (
    <main className="max-w-3xl mx-auto px-4 py-12">
      <div className="text-center mb-10">
        <h1 className="text-3xl font-bold text-gray-800">CSV・Excel 突合ツール</h1>
        <p className="mt-2 text-gray-500 text-sm">
          CSVとExcelファイルをアップロードして突合し、結果をダウンロードします
        </p>
      </div>

      <div className="bg-white rounded-2xl shadow-sm border border-gray-200 p-6 mb-6">
        <h2 className="text-sm font-semibold text-gray-500 uppercase tracking-wide mb-4">突合条件</h2>
        <ul className="space-y-2 text-sm text-gray-600">
          <li className="flex items-start gap-2">
            <span className="text-blue-500 font-bold mt-0.5">1</span>
            <div>
              <span>CSV <span className="font-semibold">M列</span>（発注伝票№）≠ 0 の場合：Excel <span className="font-semibold">J列</span>（客先注文番号）と比較　※J列に複数値含む場合も対応</span>
              <br />
              <span className="text-gray-500">CSV <span className="font-semibold">M列</span>（発注伝票№）= 0 の場合：CSV <span className="font-semibold">I列</span>（納品伝票№・ハイフン除去）と Excel <span className="font-semibold">B列</span>（伝票番号）を比較</span>
            </div>
          </li>
          <li className="flex items-start gap-2">
            <span className="text-blue-500 font-bold mt-0.5">2</span>
            <span>CSV <span className="font-semibold">AC列</span>（ＪＡＮコード）= Excel <span className="font-semibold">D列</span>（商品CD）</span>
          </li>
          <li className="flex items-start gap-2">
            <span className="text-blue-500 font-bold mt-0.5">3</span>
            <span>CSV <span className="font-semibold">W列</span>（数量）= Excel <span className="font-semibold">G列</span>（受注数量）</span>
          </li>
          <li className="flex items-start gap-2">
            <span className="text-blue-500 font-bold mt-0.5">4</span>
            <span>CSV <span className="font-semibold">Y列</span>（仕入単価）= Excel <span className="font-semibold">H列</span>（販売単価）</span>
          </li>
          <li className="flex items-start gap-2">
            <span className="text-blue-500 font-bold mt-0.5">5</span>
            <span>CSV <span className="font-semibold">AE列</span>（消費税率）= Excel <span className="font-semibold">I列</span>（課税区分）　<span className="text-gray-400">10%→5 / 8%→4 / 0%→1</span></span>
          </li>
        </ul>
        <p className="mt-3 text-xs text-gray-400">※ 上記5条件が全て一致した行のA列を黄色で着色します</p>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mb-6">
        <FileDropZone
          label="CSVファイル"
          accept=".csv"
          file={csvFile}
          onFile={setCsvFile}
          hint=".csv ファイルをアップロード"
        />
        <FileDropZone
          label="Excelファイル"
          accept=".xls,.xlsx"
          file={excelFile}
          onFile={setExcelFile}
          hint=".xls / .xlsx ファイルをアップロード"
        />
      </div>

      {status === "error" && (
        <div className="mb-4 bg-red-50 border border-red-200 rounded-xl p-4 text-sm text-red-700">
          <span className="font-semibold">エラー: </span>{errorMessage}
        </div>
      )}

      {status === "success" && matchCount && (
        <div className="mb-4 bg-green-50 border border-green-200 rounded-xl p-4 text-sm text-green-700">
          <p className="font-semibold mb-1">突合完了 - ファイルをダウンロードしました</p>
          <p>CSV側の突合行数: <span className="font-bold">{matchCount.csv}</span> 行 / Excel側の突合行数: <span className="font-bold">{matchCount.excel}</span> 行</p>
        </div>
      )}

      <div className="flex gap-3">
        <button
          onClick={handleCompare}
          disabled={!csvFile || !excelFile || status === "processing"}
          className="flex-1 bg-blue-600 hover:bg-blue-700 disabled:bg-gray-300 disabled:cursor-not-allowed text-white font-semibold py-3 px-6 rounded-xl transition-colors flex items-center justify-center gap-2"
        >
          {status === "processing" ? (
            <>
              <svg className="animate-spin h-5 w-5" viewBox="0 0 24 24" fill="none">
                <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" />
                <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4z" />
              </svg>
              処理中...
            </>
          ) : (
            <>
              <svg className="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2" />
              </svg>
              突合してダウンロード
            </>
          )}
        </button>
        {(csvFile || excelFile || status !== "idle") && (
          <button
            onClick={reset}
            className="bg-gray-100 hover:bg-gray-200 text-gray-700 font-semibold py-3 px-5 rounded-xl transition-colors"
          >
            リセット
          </button>
        )}
      </div>
    </main>
  );
}
