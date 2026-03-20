import { z } from "zod";
import { listSites, getSite, listSiteDrives } from "../sharepoint/client.js";
import type { GraphSite, GraphDrive } from "../sharepoint/types.js";

// ─── Schema definitions ────────────────────────────────────────────────────────

export const listSitesSchema = z.object({
  search: z
    .string()
    .optional()
    .describe(
      "Optional search query to filter sites by name or keyword. Leave empty to list sites you follow."
    ),
});

export const getSiteSchema = z.object({
  siteId: z
    .string()
    .describe(
      'Site ID (from list_sharepoint_sites) or in format "hostname,siteId,webId" or "hostname:/path/to/site"'
    ),
});

export const listDrivesSchema = z.object({
  siteId: z
    .string()
    .describe("Site ID obtained from list_sharepoint_sites tool"),
});

// ─── Formatters ───────────────────────────────────────────────────────────────

function formatSite(s: GraphSite): string {
  return [
    `📁 ${s.displayName ?? s.name}`,
    `   ID: ${s.id}`,
    `   URL: ${s.webUrl}`,
    s.description ? `   Description: ${s.description}` : null,
    s.lastModifiedDateTime
      ? `   Last modified: ${new Date(s.lastModifiedDateTime).toLocaleString()}`
      : null,
  ]
    .filter(Boolean)
    .join("\n");
}

function formatDrive(d: GraphDrive): string {
  const quota = d.quota
    ? `   Quota: ${formatBytes(d.quota.used)} used of ${formatBytes(d.quota.total)}`
    : null;
  return [
    `💾 ${d.name}`,
    `   ID: ${d.id}`,
    `   Type: ${d.driveType}`,
    `   URL: ${d.webUrl}`,
    d.description ? `   Description: ${d.description}` : null,
    quota,
  ]
    .filter(Boolean)
    .join("\n");
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024)
    return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
  return `${(bytes / 1024 / 1024 / 1024).toFixed(2)} GB`;
}

// ─── Tool handlers ────────────────────────────────────────────────────────────

export async function handleListSites(
  args: z.infer<typeof listSitesSchema>,
  onAuth: (msg: string) => void
): Promise<string> {
  const sites = await listSites(args.search, onAuth);

  if (sites.length === 0) {
    return args.search
      ? `No sites found matching "${args.search}".`
      : "No SharePoint sites found. Make sure you have access to SharePoint sites in your organization.";
  }

  const header = args.search
    ? `Found ${sites.length} site(s) matching "${args.search}":\n`
    : `SharePoint sites you have access to (${sites.length}):\n`;

  return header + sites.map(formatSite).join("\n\n");
}

export async function handleGetSite(
  args: z.infer<typeof getSiteSchema>,
  onAuth: (msg: string) => void
): Promise<string> {
  const site = await getSite(args.siteId, onAuth);
  return `Site details:\n\n${formatSite(site)}`;
}

export async function handleListDrives(
  args: z.infer<typeof listDrivesSchema>,
  onAuth: (msg: string) => void
): Promise<string> {
  const drives = await listSiteDrives(args.siteId, onAuth);

  if (drives.length === 0) {
    return `No document libraries found for site ${args.siteId}.`;
  }

  return (
    `Document libraries (${drives.length}) for site ${args.siteId}:\n\n` +
    drives.map(formatDrive).join("\n\n")
  );
}
