/**
 * Token store using a local file cache.
 * Falls back to file-based storage if keytar (system keychain) is unavailable.
 */
import { readFileSync, writeFileSync, existsSync, mkdirSync } from "fs";
import { join } from "path";

const TOKEN_DIR = join(process.env.HOME ?? "~", ".sharepoint-mcp");
const TOKEN_FILE = join(TOKEN_DIR, "tokens.json");

export interface TokenCache {
  accessToken: string;
  refreshToken?: string;
  expiresAt: number; // Unix timestamp ms
  account?: {
    homeAccountId: string;
    username: string;
    name?: string;
  };
}

function ensureDir(): void {
  if (!existsSync(TOKEN_DIR)) {
    mkdirSync(TOKEN_DIR, { recursive: true, mode: 0o700 });
  }
}

export function saveTokens(cache: TokenCache): void {
  ensureDir();
  writeFileSync(TOKEN_FILE, JSON.stringify(cache, null, 2), {
    encoding: "utf-8",
    mode: 0o600,
  });
}

export function loadTokens(): TokenCache | null {
  if (!existsSync(TOKEN_FILE)) return null;
  try {
    const raw = readFileSync(TOKEN_FILE, "utf-8");
    return JSON.parse(raw) as TokenCache;
  } catch {
    return null;
  }
}

export function clearTokens(): void {
  if (existsSync(TOKEN_FILE)) {
    writeFileSync(TOKEN_FILE, "{}", { mode: 0o600 });
  }
}

export function isTokenExpired(cache: TokenCache): boolean {
  // Consider expired if less than 5 minutes remain
  return Date.now() >= cache.expiresAt - 5 * 60 * 1000;
}
