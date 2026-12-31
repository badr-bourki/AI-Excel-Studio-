import type { Metadata, Viewport } from "next";
import "./globals.css";
import PwaInstall from "./pwa";

export const metadata: Metadata = {
  title: "AI Excel Studio — مساعد Excel الذكي",
  description:
    "مساعد Excel للعمل الإداري: اصف الجدول، عدّله مباشرة، ونزّل XLSX حقيقيًا.",
  manifest: "/manifest.webmanifest",
  icons: {
    icon: [
      { url: "/icon-192.png", sizes: "192x192", type: "image/png" },
      { url: "/icon-512.png", sizes: "512x512", type: "image/png" },
      { url: "/logo.svg", type: "image/svg+xml" },
    ],
    apple: "/icon-192.png",
  },
  appleWebApp: { capable: true, title: "AI Excel Studio" },
};

export const viewport: Viewport = { themeColor: "#0f766e" };

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="ar" dir="rtl">
      <body>
        {children}
        <PwaInstall />
      </body>
    </html>
  );
}
