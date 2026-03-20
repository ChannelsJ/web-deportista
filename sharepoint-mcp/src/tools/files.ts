import { z } from "zod";
import {
  listDriveItems,
  listDriveItemsByPath,
  getDriveItem,
  searchDrive,
  getDownloadUrl,
  getFileContent,
  listMyDrives,
  listSiteRootFiles,
} from "../sharepoint/client.js";
import type { GraphDriveItem } from "../sharepoint/types.js";

// ─── Schemas ──────────────────────────────────────────────────────────────────

export const listFilesSchema = z.object({
  driveId: z.string().describe("Drive ID obtained from list_site_drives tool"),
  itemId: z
    .string()
    .optional()
    .describe(
      'Item ID of the folder to list. Use "root" or omit to list the root folder.'
    ),
  path: z
    .string()
    .optional()
    .describe(
      'Folder path relative to drive root, e.g. "Documents/Reports". Use this OR itemId, not both.'
    ),
});

export const getFileSchema = z.object({
  driveId: z.string().describe("Drive ID"),
  itemId: z.string().describe("Item ID of the file or folder"),
});

export const searchFilesSchema = z.object({
  driveId: z.string().describe("Drive ID to search within"),
  query: z.string().describe("Search query string"),
});

export const downloadUrlSchema = z.object({
  driveId: z.string().describe("Drive ID"),
  itemId: z.string().describe("File item ID"),
});

export const readFileSchema = z.object({
  driveId: z.string().describe("Drive ID"),
  itemId: z.string().describe("File item ID"),
  maxChars: z
    .number()
    .optional()
    .default(8000)
    .describe("Maximum characters to return (default 8000)"),
});

export const listMyDrivesSchema = z.object({});

export const listSiteFilesSchema = z.object({
  siteId: z
    .string()
    .describe("SharePoint site ID to browse the default document library"),
});

// ─── Formatters ───────────────────────────────────────────────────────────────

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024)
    return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
  return `${(bytes / 1024 / 1024 / 1024).toFixed(2)} GB`;
}

function formatItem(item: GraphDriveItem): string {
  const isFolder = !!item.folder;
  const icon = isFolder ? "📁" : "📄";
  const size =
    !isFolder && item.size !== undefined ? ` (${formatBytes(item.size)})` : "";
  const children =
    isFolder && item.folder
      ? ` [${item.folder.childCount} items]`
      : "";
  const modified = item.lastModifiedDateTime
    ? new Date(item.lastModifiedDateTime).toLocaleString()
    : "unknown";
  const modifiedBy =
    item.lastModifiedBy?.user?.displayName ?? item.lastModifiedBy?.user?.email;

  return [
    `${icon} ${item.name}${size}${children}`,
    `   ID: ${item.id}`,
    `   URL: ${item.webUrl}`,
    `   Modified: ${modified}${modifiedBy ? ` by ${modifiedBy}` : ""}`,
    isFolder ? null : `   MIME: ${item.file?.mimeType ?? "unknown"}`,
  ]
    .filter(Boolean)
    .join("\n");
}

// ─── Tool handlers ────────────────────────────────────────────────────────────

export async function handleListFiles(
  args: z.infer<typeof listFilesSchema>,
  onAuth: (msg: string) => void
): Promise<string> {
  let items: GraphDriveItem[];

  if (args.path) {
    items = await listDriveItemsByPath(args.driveId, args.path, onAuth);
  } else {
    items = await listDriveItems(
      args.driveId,
      args.itemId ?? "root",
      onAuth
    );
  }

  if (items.length === 0) {
    return "This folder is empty.";
  }

  const folders = items.filter((i) => i.folder);
  const files = items.filter((i) => !i.folder);

  const sections: string[] = [];
  if (folders.length > 0) {
    sections.push(
      `Folders (${folders.length}):\n` + folders.map(formatItem).join("\n\n")
    );
  }
  if (files.length > 0) {
    sections.push(
      `Files (${files.length}):\n` + files.map(formatItem).join("\n\n")
    );
  }

  return sections.join("\n\n---\n\n");
}

export async function handleGetFile(
  args: z.infer<typeof getFileSchema>,
  onAuth: (msg: string) => void
): Promise<string> {
  const item = await getDriveItem(args.driveId, args.itemId, onAuth);
  return `Item details:\n\n${formatItem(item)}`;
}

export async function handleSearchFiles(
  args: z.infer<typeof searchFilesSchema>,
  onAuth: (msg: string) => void
): Promise<string> {
  const items = await searchDrive(args.driveId, args.query, onAuth);

  if (items.length === 0) {
    return `No files or folders found matching "${args.query}".`;
  }

  return (
    `Search results for "${args.query}" (${items.length} found):\n\n` +
    items.map(formatItem).join("\n\n")
  );
}

export async function handleGetDownloadUrl(
  args: z.infer<typeof downloadUrlSchema>,
  onAuth: (msg: string) => void
): Promise<string> {
  const url = await getDownloadUrl(args.driveId, args.itemId, onAuth);
  return (
    `Download URL (valid for a short time):\n${url}\n\n` +
    `Note: This URL provides temporary direct access to the file without authentication.`
  );
}

export async function handleReadFile(
  args: z.infer<typeof readFileSchema>,
  onAuth: (msg: string) => void
): Promise<string> {
  const content = await getFileContent(args.driveId, args.itemId, onAuth);
  const maxChars = args.maxChars ?? 8000;

  if (content.length <= maxChars) {
    return `File content:\n\n${content}`;
  }

  return (
    `File content (truncated to ${maxChars} characters):\n\n` +
    content.slice(0, maxChars) +
    `\n\n[... ${content.length - maxChars} more characters truncated]`
  );
}

export async function handleListMyDrives(
  _args: z.infer<typeof listMyDrivesSchema>,
  onAuth: (msg: string) => void
): Promise<string> {
  const drives = await listMyDrives(onAuth);

  if (drives.length === 0) {
    return "No drives found for your account.";
  }

  return (
    `Your drives (${drives.length}):\n\n` +
    drives
      .map(
        (d) =>
          `💾 ${d.name}\n   ID: ${d.id}\n   Type: ${d.driveType}\n   URL: ${d.webUrl}`
      )
      .join("\n\n")
  );
}

export async function handleListSiteFiles(
  args: z.infer<typeof listSiteFilesSchema>,
  onAuth: (msg: string) => void
): Promise<string> {
  const items = await listSiteRootFiles(args.siteId, onAuth);

  if (items.length === 0) {
    return "The site's default document library is empty.";
  }

  const folders = items.filter((i) => i.folder);
  const files = items.filter((i) => !i.folder);

  const sections: string[] = [];
  if (folders.length > 0) {
    sections.push(
      `Folders (${folders.length}):\n` + folders.map(formatItem).join("\n\n")
    );
  }
  if (files.length > 0) {
    sections.push(
      `Files (${files.length}):\n` + files.map(formatItem).join("\n\n")
    );
  }

  return sections.join("\n\n---\n\n");
}
