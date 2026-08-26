export function isLoopbackAddress(value) {
  const normalized = String(value ?? "").toLowerCase();
  return normalized === "::1" || normalized.startsWith("127.") || normalized.startsWith("::ffff:127.");
}

export function isPublicApiRead(method, parts) {
  return method === "GET"
    && ((parts[1] === "public" && parts[2] === "fieldsets") || parts[1] === "health");
}
