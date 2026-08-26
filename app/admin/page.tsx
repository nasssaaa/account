import { headers } from "next/headers";
import { notFound } from "next/navigation";
import ExcelWorkbench from "../ExcelWorkbench";

function isLoopbackAddress(value: string): boolean {
  const normalized = value.trim().replace(/^\[|\]$/g, "").toLowerCase();
  return normalized === "localhost"
    || normalized === "::1"
    || normalized.startsWith("127.")
    || normalized.startsWith("::ffff:127.");
}

function requestHostName(host: string): string {
  try {
    return new URL(`http://${host}`).hostname;
  } catch {
    return "";
  }
}

export default async function AdminPage() {
  const requestHeaders = await headers();
  const forwardedAddress = requestHeaders.get("x-forwarded-for")?.split(",")[0]?.trim();
  const hostName = requestHostName(requestHeaders.get("host") ?? "");
  if (!isLoopbackAddress(hostName) || (forwardedAddress && !isLoopbackAddress(forwardedAddress))) notFound();

  return <ExcelWorkbench />;
}
