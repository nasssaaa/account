import type { Metadata } from "next";

export const metadata: Metadata = {
  title: "管理员工作台 · Excel 字段解析器",
  description: "维护工作簿、字段集和解析公式的本机管理员工作台。",
  robots: { index: false, follow: false },
};

export default function AdminLayout({ children }: Readonly<{ children: React.ReactNode }>) {
  return children;
}
