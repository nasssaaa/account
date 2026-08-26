import assert from "node:assert/strict";
import test from "node:test";
import { isLoopbackAddress, isPublicApiRead } from "../scripts/local-access.mjs";

test("recognizes only loopback clients as local administrators", () => {
  assert.equal(isLoopbackAddress("127.0.0.1"), true);
  assert.equal(isLoopbackAddress("::1"), true);
  assert.equal(isLoopbackAddress("::ffff:127.0.0.1"), true);
  assert.equal(isLoopbackAddress("192.168.10.20"), false);
  assert.equal(isLoopbackAddress("::ffff:192.168.10.20"), false);
});

test("remote users can read rules and health but cannot reach maintenance APIs", () => {
  assert.equal(isPublicApiRead("GET", ["api", "public", "fieldsets"]), true);
  assert.equal(isPublicApiRead("GET", ["api", "health"]), true);
  assert.equal(isPublicApiRead("GET", ["api", "fieldsets"]), false);
  assert.equal(isPublicApiRead("PUT", ["api", "fieldsets", "rules"]), false);
  assert.equal(isPublicApiRead("DELETE", ["api", "workbooks", "book"]), false);
});
