import { readFileSync, existsSync } from "fs";
import { join, dirname } from "path";
import { fileURLToPath } from "url";

const __dirname = dirname(fileURLToPath(import.meta.url));

export interface AuthConfig {
  clientId: string;
  tenantId: string;
  scopes: string[];
}

function loadConfig(): AuthConfig {
  // Priority: env vars > config file
  const clientId = process.env.SHAREPOINT_CLIENT_ID;
  const tenantId = process.env.SHAREPOINT_TENANT_ID;

  if (clientId && tenantId) {
    return {
      clientId,
      tenantId,
      scopes: [
        "Files.Read.All",
        "Sites.Read.All",
        "User.Read",
        "offline_access",
      ],
    };
  }

  // Try loading from config file
  const configPaths = [
    join(process.cwd(), "sharepoint-mcp.config.json"),
    join(__dirname, "../../sharepoint-mcp.config.json"),
    join(process.env.HOME ?? "~", ".sharepoint-mcp", "config.json"),
  ];

  for (const configPath of configPaths) {
    if (existsSync(configPath)) {
      const raw = readFileSync(configPath, "utf-8");
      const cfg = JSON.parse(raw) as Partial<AuthConfig>;
      if (cfg.clientId && cfg.tenantId) {
        return {
          clientId: cfg.clientId,
          tenantId: cfg.tenantId,
          scopes: cfg.scopes ?? [
            "Files.Read.All",
            "Sites.Read.All",
            "User.Read",
            "offline_access",
          ],
        };
      }
    }
  }

  throw new Error(
    "Missing SharePoint OAuth configuration.\n" +
      "Set SHAREPOINT_CLIENT_ID and SHAREPOINT_TENANT_ID environment variables,\n" +
      "or create a sharepoint-mcp.config.json file with { clientId, tenantId }.\n\n" +
      "See README.md for setup instructions."
  );
}

export const authConfig = loadConfig();
