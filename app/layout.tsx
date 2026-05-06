import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "CSV・Excel 突合ツール",
  description: "CSVファイルとExcelファイルを突合して差分を出力します",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="ja">
      <body className="bg-gray-50 min-h-screen">{children}</body>
    </html>
  );
}
