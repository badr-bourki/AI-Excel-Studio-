import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "AI Excel Studio — مساعد Excel الذكي",
  description: "مساعد Excel محلي للعمل الإداري: اصف الجدول، عدّله مباشرة، ونزّل XLSX حقيقيًا.",
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="ar" dir="rtl">
      <body>{children}</body>
    </html>
  );
}
