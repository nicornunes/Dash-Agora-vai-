/**
 * Minimal auth middleware skeleton.
 *
 * This is a starter module so CI (lint + typecheck + test) has real code to
 * run against. Replace with the real auth implementation as it lands.
 */

export interface AuthRequest {
  headers: Record<string, string | undefined>;
}

export interface AuthResult {
  authenticated: boolean;
  token: string | null;
}

const BEARER_PREFIX = "Bearer ";

/**
 * Extract a bearer token from an Authorization header.
 * Returns the raw token, or null when absent or malformed.
 */
export function extractBearerToken(req: AuthRequest): string | null {
  const header = req.headers["authorization"] ?? req.headers["Authorization"];
  if (!header || !header.startsWith(BEARER_PREFIX)) {
    return null;
  }
  const token = header.slice(BEARER_PREFIX.length).trim();
  return token.length > 0 ? token : null;
}

/**
 * Authenticate a request by presence of a well-formed bearer token.
 * Real validation (signature, expiry, revocation) belongs here later.
 */
export function authenticate(req: AuthRequest): AuthResult {
  const token = extractBearerToken(req);
  return { authenticated: token !== null, token };
}
