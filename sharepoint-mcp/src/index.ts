#!/usr/bin/env node
/**
 * SharePoint MCP Server
 *
 * Exposes SharePoint files and folders to Foundry (or any MCP client)
 * using the authenticated user's OAuth tokens via Microsoft Graph API.
 *
 * Authentication: Device Code Flow (no admin consent required)
 * Transport: stdio (standard MCP transport)
 */
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
  ErrorCode,
  McpError,
} from "@modelcontextprotocol/sdk/types.js";
import { z } from "zod";

import {
  listSitesSchema,
  getSiteSchema,
  listDrivesSchema,
  handleListSites,
  handleGetSite,
  handleListDrives,
} from "./tools/sites.js";

import {
  listFilesSchema,
  getFileSchema,
  searchFilesSchema,
  downloadUrlSchema,
  readFileSchema,
  listMyDrivesSchema,
  listSiteFilesSchema,
  handleListFiles,
  handleGetFile,
  handleSearchFiles,
  handleGetDownloadUrl,
  handleReadFile,
  handleListMyDrives,
  handleListSiteFiles,
} from "./tools/files.js";

import { getAuthenticatedUser } from "./auth/oauth.js";

// ─── Server setup ──────────────────────────────────────────────────────────────

const server = new Server(
  {
    name: "sharepoint-mcp",
    version: "1.0.0",
  },
  {
    capabilities: {
      tools: {},
    },
  }
);

// Device code messages must go to stderr so they don't corrupt the stdio MCP stream
function onAuth(message: string): void {
  process.stderr.write(message + "\n");
}

// ─── Tool registry ─────────────────────────────────────────────────────────────

const TOOLS = [
  {
    name: "list_sharepoint_sites",
    description:
      "List SharePoint sites the authenticated user has access to. Optionally search by keyword. Returns site IDs needed for other tools.",
    inputSchema: {
      type: "object" as const,
      properties: {
        search: {
          type: "string",
          description:
            "Optional search query to filter sites. Leave empty for sites you follow.",
        },
      },
      required: [],
    },
  },
  {
    name: "get_sharepoint_site",
    description:
      "Get detailed information about a specific SharePoint site by its ID.",
    inputSchema: {
      type: "object" as const,
      properties: {
        siteId: {
          type: "string",
          description:
            'Site ID (from list_sharepoint_sites) or "hostname,siteId,webId" format',
        },
      },
      required: ["siteId"],
    },
  },
  {
    name: "list_site_drives",
    description:
      "List document libraries (drives) within a SharePoint site. Returns drive IDs needed for file browsing.",
    inputSchema: {
      type: "object" as const,
      properties: {
        siteId: {
          type: "string",
          description: "Site ID from list_sharepoint_sites",
        },
      },
      required: ["siteId"],
    },
  },
  {
    name: "list_my_drives",
    description:
      "List the current user's OneDrive personal drives. Useful as a starting point for browsing personal files.",
    inputSchema: {
      type: "object" as const,
      properties: {},
      required: [],
    },
  },
  {
    name: "list_files",
    description:
      "List files and folders inside a SharePoint document library (drive). Can list by folder item ID or by path. Start with itemId='root' or omit it to see the root.",
    inputSchema: {
      type: "object" as const,
      properties: {
        driveId: {
          type: "string",
          description: "Drive ID from list_site_drives or list_my_drives",
        },
        itemId: {
          type: "string",
          description:
            'Folder item ID to list. Omit or use "root" for the root folder.',
        },
        path: {
          type: "string",
          description:
            'Alternative to itemId: folder path relative to root, e.g. "Documents/Reports/2024"',
        },
      },
      required: ["driveId"],
    },
  },
  {
    name: "list_site_files",
    description:
      "Quickly list files in the root of a SharePoint site's default document library without needing a drive ID.",
    inputSchema: {
      type: "object" as const,
      properties: {
        siteId: {
          type: "string",
          description: "SharePoint site ID",
        },
      },
      required: ["siteId"],
    },
  },
  {
    name: "get_file_info",
    description:
      "Get detailed metadata for a specific file or folder: name, size, dates, author, MIME type, URL.",
    inputSchema: {
      type: "object" as const,
      properties: {
        driveId: { type: "string", description: "Drive ID" },
        itemId: { type: "string", description: "Item ID" },
      },
      required: ["driveId", "itemId"],
    },
  },
  {
    name: "search_files",
    description:
      "Full-text search for files and folders within a specific drive. Returns matching items with their IDs.",
    inputSchema: {
      type: "object" as const,
      properties: {
        driveId: { type: "string", description: "Drive ID to search within" },
        query: { type: "string", description: "Search query string" },
      },
      required: ["driveId", "query"],
    },
  },
  {
    name: "get_download_url",
    description:
      "Get a temporary direct download URL for a file. The URL works without authentication for a limited time.",
    inputSchema: {
      type: "object" as const,
      properties: {
        driveId: { type: "string", description: "Drive ID" },
        itemId: { type: "string", description: "File item ID" },
      },
      required: ["driveId", "itemId"],
    },
  },
  {
    name: "read_file_content",
    description:
      "Read the text content of a file (works for .txt, .md, .csv, .json, .xml, .html and other text formats). Returns up to maxChars characters.",
    inputSchema: {
      type: "object" as const,
      properties: {
        driveId: { type: "string", description: "Drive ID" },
        itemId: { type: "string", description: "File item ID" },
        maxChars: {
          type: "number",
          description: "Maximum characters to return (default 8000)",
        },
      },
      required: ["driveId", "itemId"],
    },
  },
  {
    name: "whoami",
    description:
      "Show the currently authenticated Microsoft user. Triggers authentication (Device Code Flow) if not yet logged in.",
    inputSchema: {
      type: "object" as const,
      properties: {},
      required: [],
    },
  },
] as const;

// ─── List tools handler ────────────────────────────────────────────────────────

server.setRequestHandler(ListToolsRequestSchema, async () => ({
  tools: TOOLS,
}));

// ─── Call tool handler ─────────────────────────────────────────────────────────

server.setRequestHandler(CallToolRequestSchema, async (request) => {
  const { name, arguments: args } = request.params;

  try {
    let result: string;

    switch (name) {
      case "list_sharepoint_sites": {
        const parsed = listSitesSchema.parse(args ?? {});
        result = await handleListSites(parsed, onAuth);
        break;
      }
      case "get_sharepoint_site": {
        const parsed = getSiteSchema.parse(args);
        result = await handleGetSite(parsed, onAuth);
        break;
      }
      case "list_site_drives": {
        const parsed = listDrivesSchema.parse(args);
        result = await handleListDrives(parsed, onAuth);
        break;
      }
      case "list_my_drives": {
        result = await handleListMyDrives({}, onAuth);
        break;
      }
      case "list_files": {
        const parsed = listFilesSchema.parse(args);
        result = await handleListFiles(parsed, onAuth);
        break;
      }
      case "list_site_files": {
        const parsed = listSiteFilesSchema.parse(args);
        result = await handleListSiteFiles(parsed, onAuth);
        break;
      }
      case "get_file_info": {
        const parsed = getFileSchema.parse(args);
        result = await handleGetFile(parsed, onAuth);
        break;
      }
      case "search_files": {
        const parsed = searchFilesSchema.parse(args);
        result = await handleSearchFiles(parsed, onAuth);
        break;
      }
      case "get_download_url": {
        const parsed = downloadUrlSchema.parse(args);
        result = await handleGetDownloadUrl(parsed, onAuth);
        break;
      }
      case "read_file_content": {
        const parsed = readFileSchema.parse(args);
        result = await handleReadFile(parsed, onAuth);
        break;
      }
      case "whoami": {
        const user = await getAuthenticatedUser().catch(() => null);
        if (user) {
          result = `Authenticated as: ${user}`;
        } else {
          // Trigger auth flow
          const { getAccessToken } = await import("./auth/oauth.js");
          await getAccessToken(onAuth);
          const newUser = await getAuthenticatedUser();
          result = newUser
            ? `Authenticated successfully as: ${newUser}`
            : "Authentication completed but could not retrieve user info.";
        }
        break;
      }
      default:
        throw new McpError(ErrorCode.MethodNotFound, `Unknown tool: ${name}`);
    }

    return {
      content: [{ type: "text" as const, text: result }],
    };
  } catch (err) {
    if (err instanceof McpError) throw err;
    const message = err instanceof Error ? err.message : String(err);
    return {
      content: [{ type: "text" as const, text: `Error: ${message}` }],
      isError: true,
    };
  }
});

// ─── Start server ──────────────────────────────────────────────────────────────

async function main(): Promise<void> {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  process.stderr.write("SharePoint MCP server started (stdio transport)\n");
}

main().catch((err) => {
  process.stderr.write(`Fatal error: ${err}\n`);
  process.exit(1);
});
