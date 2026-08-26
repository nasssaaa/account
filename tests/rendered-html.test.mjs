import assert from "node:assert/strict";
import test from "node:test";

async function render(url = "http://localhost/") {
  const workerUrl = new URL("../dist/server/index.js", import.meta.url);
  workerUrl.searchParams.set("test", `${process.pid}-${Date.now()}`);
  const { default: worker } = await import(workerUrl.href);
  return worker.fetch(
    new Request(url, { headers: { accept: "text/html", host: new URL(url).host } }),
    { ASSETS: { fetch: async () => new Response("Not found", { status: 404 }) } },
    { waitUntil() {}, passThroughOnException() {} },
  );
}

test("server-renders the comparison-only user workspace", async () => {
  const response = await render();
  assert.equal(response.status, 200);
  assert.match(response.headers.get("content-type") ?? "", /^text\/html\b/i);
  const html = await response.text();
  assert.match(html, /<title>Excel 字段解析器<\/title>/);
  assert.match(html, /Excel 表格对比/);
  assert.match(html, /用户模式/);
  assert.match(html, /请选择两份工作簿/);
  assert.match(html, /导出对比结果/);
  assert.doesNotMatch(html, /销售汇总|销售月报（示例）|返回示例/);
  assert.doesNotMatch(html, /管理员工作台/);
  assert.doesNotMatch(html, /关键结果|明细列表|计算报告/);
  assert.doesNotMatch(html, /codex-preview|Your site is taking shape|SkeletonPreview/);
});

test("serves the maintenance workspace only on a loopback host", async () => {
  const localResponse = await render("http://127.0.0.1/admin");
  assert.equal(localResponse.status, 200);
  const localHtml = await localResponse.text();
  assert.match(localHtml, /管理员工作台 · Excel 字段解析器/);
  assert.match(localHtml, /搜索并选择字段集/);
  assert.match(localHtml, /表格对比/);
  assert.match(localHtml, /匹配精度/);

  const remoteResponse = await render("http://192.168.10.20/admin");
  assert.equal(remoteResponse.status, 404);
});
