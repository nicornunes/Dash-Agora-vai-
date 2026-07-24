import { test } from "node:test";
import assert from "node:assert/strict";
import {
  authenticate,
  extractBearerToken,
  type AuthRequest,
} from "../../src/auth/middleware.ts";

function req(headers: Record<string, string | undefined>): AuthRequest {
  return { headers };
}

test("extractBearerToken returns the token for a valid header", () => {
  assert.equal(extractBearerToken(req({ authorization: "Bearer abc123" })), "abc123");
});

test("extractBearerToken handles capitalized header name", () => {
  assert.equal(extractBearerToken(req({ Authorization: "Bearer xyz" })), "xyz");
});

test("extractBearerToken returns null when header is missing", () => {
  assert.equal(extractBearerToken(req({})), null);
});

test("extractBearerToken returns null for a non-bearer scheme", () => {
  assert.equal(extractBearerToken(req({ authorization: "Basic abc123" })), null);
});

test("extractBearerToken returns null for an empty token", () => {
  assert.equal(extractBearerToken(req({ authorization: "Bearer   " })), null);
});

test("authenticate succeeds with a valid token", () => {
  const result = authenticate(req({ authorization: "Bearer token" }));
  assert.deepEqual(result, { authenticated: true, token: "token" });
});

test("authenticate fails without a token", () => {
  const result = authenticate(req({}));
  assert.deepEqual(result, { authenticated: false, token: null });
});
