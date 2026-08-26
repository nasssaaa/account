import type { Metadata } from "next";
import { Geist, Geist_Mono } from "next/font/google";
import { headers } from "next/headers";
import "./globals.css";

const geistSans = Geist({
  variable: "--font-geist-sans",
  subsets: ["latin"],
});

const geistMono = Geist_Mono({
  variable: "--font-geist-mono",
  subsets: ["latin"],
});

export async function generateMetadata(): Promise<Metadata> {
  const requestHeaders = await headers();
  const host = requestHeaders.get("host") ?? "localhost:3000";
  const hostName = (() => { try { return new URL(`http://${host}`).hostname.replace(/^\[|\]$/g, ""); } catch { return ""; } })();
  const isLoopback = hostName === "localhost" || hostName === "::1" || hostName.startsWith("127.");
  const configuredOrigin = process.env.NEXT_PUBLIC_SITE_ORIGIN?.replace(/\/$/, "");
  const trustedOrigin = configuredOrigin || (isLoopback ? `http://${host}` : null);
  const description = "导入 Excel，选择管理员配置的字段集，快速完成工作表计算并导出解析结果。";
  const image = trustedOrigin ? `${trustedOrigin}/og.png` : null;

  return {
    title: "Excel 字段解析器",
    description,
    icons: { icon: "/favicon.svg", shortcut: "/favicon.svg" },
    openGraph: {
      title: "Excel 字段解析器",
      description,
      type: "website",
      locale: "zh_CN",
      images: image ? [{ url: image, width: 1200, height: 630, alt: "Excel 数据解析中心" }] : undefined,
    },
    twitter: {
      card: "summary_large_image",
      title: "Excel 字段解析器",
      description,
      images: image ? [image] : undefined,
    },
  };
}

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="zh-CN">
      <body
        className={`${geistSans.variable} ${geistMono.variable} antialiased`}
      >
        {children}
      </body>
    </html>
  );
}
