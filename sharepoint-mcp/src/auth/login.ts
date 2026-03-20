#!/usr/bin/env node
/**
 * Standalone login script.
 * Run: npm run auth
 */
import { getAccessToken, getAuthenticatedUser } from "./oauth.js";

const existing = await getAuthenticatedUser();
if (existing) {
  console.log(`Already authenticated as: ${existing}`);
  console.log('Run "npm run auth:logout" to switch accounts.');
  process.exit(0);
}

console.log("Starting SharePoint authentication...");
try {
  await getAccessToken((msg) => process.stdout.write(msg));
  const user = await getAuthenticatedUser();
  console.log(`\n✅ Authenticated successfully as: ${user}`);
} catch (err) {
  console.error("Authentication failed:", err);
  process.exit(1);
}
