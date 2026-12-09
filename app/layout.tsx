import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Q.S.C. Store Assessment Dashboard",
  description: "สรุปผล Q.S.C. รายช่วงเวลา วิเคราะห์ร้าน OM และ Area Coach พร้อมส่งออก PowerPoint",
  icons: {
    icon: "/favicon.svg",
    shortcut: "/favicon.svg",
  },
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="th">
      <body className="antialiased">{children}</body>
    </html>
  );
}
