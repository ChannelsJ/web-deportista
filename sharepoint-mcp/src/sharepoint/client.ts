/**
 * Microsoft Graph API client for SharePoint.
 * All requests are made with the authenticated user's delegated token.
 */
import axios, { AxiosInstance, AxiosError } from "axios";
import { getAccessToken } from "../auth/oauth.js";
import type {
  GraphSite,
  GraphDrive,
  GraphDriveItem,
  GraphListResponse,
} from "./types.js";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

function createGraphClient(accessToken: string): AxiosInstance {
  return axios.create({
    baseURL: GRAPH_BASE,
    headers: {
      Authorization: `Bearer ${accessToken}`,
      "Content-Type": "application/json",
    },
  });
}

async function graphClient(
  deviceCodeCb?: (msg: string) => void
): Promise<AxiosInstance> {
  const token = await getAccessToken(deviceCodeCb);
  return createGraphClient(token);
}

function handleGraphError(err: unknown): never {
  if (err instanceof AxiosError) {
    const data = err.response?.data as
      | { error?: { message?: string; code?: string } }
      | undefined;
    const msg = data?.error?.message ?? err.message;
    const code = data?.error?.code ?? err.response?.status;
    throw new Error(`Microsoft Graph error [${code}]: ${msg}`);
  }
  throw err;
}

/** Paginate through all results of a Graph list endpoint */
async function getAllPages<T>(
  client: AxiosInstance,
  url: string,
  params?: Record<string, string>
): Promise<T[]> {
  const results: T[] = [];
  let nextLink: string | undefined = url;
  let isFirst = true;

  while (nextLink) {
    const response = await client.get<GraphListResponse<T>>(
      isFirst ? nextLink : nextLink,
      isFirst ? { params } : {}
    );
    results.push(...response.data.value);
    nextLink = response.data["@odata.nextLink"];
    isFirst = false;
  }

  return results;
}

// ─── Sites ────────────────────────────────────────────────────────────────────

/** List SharePoint sites the user has access to */
export async function listSites(
  searchQuery?: string,
  deviceCodeCb?: (msg: string) => void
): Promise<GraphSite[]> {
  const client = await graphClient(deviceCodeCb);
  try {
    if (searchQuery) {
      const items = await getAllPages<GraphSite>(client, "/sites", {
        search: searchQuery,
      });
      return items;
    }
    // Get sites the user follows + root site
    const [followed, root] = await Promise.allSettled([
      getAllPages<GraphSite>(client, "/me/followedSites"),
      client.get<GraphSite>("/sites/root"),
    ]);

    const sites: GraphSite[] = [];
    if (root.status === "fulfilled") sites.push(root.value.data);
    if (followed.status === "fulfilled") sites.push(...followed.value);

    return sites;
  } catch (err) {
    handleGraphError(err);
  }
}

/** Get a specific site by ID or hostname:path */
export async function getSite(
  siteId: string,
  deviceCodeCb?: (msg: string) => void
): Promise<GraphSite> {
  const client = await graphClient(deviceCodeCb);
  try {
    const response = await client.get<GraphSite>(`/sites/${siteId}`);
    return response.data;
  } catch (err) {
    handleGraphError(err);
  }
}

// ─── Drives ───────────────────────────────────────────────────────────────────

/** List document libraries (drives) for a site */
export async function listSiteDrives(
  siteId: string,
  deviceCodeCb?: (msg: string) => void
): Promise<GraphDrive[]> {
  const client = await graphClient(deviceCodeCb);
  try {
    return await getAllPages<GraphDrive>(client, `/sites/${siteId}/drives`);
  } catch (err) {
    handleGraphError(err);
  }
}

/** List the current user's OneDrive drives */
export async function listMyDrives(
  deviceCodeCb?: (msg: string) => void
): Promise<GraphDrive[]> {
  const client = await graphClient(deviceCodeCb);
  try {
    return await getAllPages<GraphDrive>(client, "/me/drives");
  } catch (err) {
    handleGraphError(err);
  }
}

// ─── Files & Folders ──────────────────────────────────────────────────────────

/** List children of a folder in a drive */
export async function listDriveItems(
  driveId: string,
  itemId: string = "root",
  deviceCodeCb?: (msg: string) => void
): Promise<GraphDriveItem[]> {
  const client = await graphClient(deviceCodeCb);
  try {
    const url =
      itemId === "root"
        ? `/drives/${driveId}/root/children`
        : `/drives/${driveId}/items/${itemId}/children`;
    return await getAllPages<GraphDriveItem>(client, url, {
      $select:
        "id,name,webUrl,size,createdDateTime,lastModifiedDateTime,folder,file,parentReference,createdBy,lastModifiedBy",
    });
  } catch (err) {
    handleGraphError(err);
  }
}

/** List children by path within a drive */
export async function listDriveItemsByPath(
  driveId: string,
  folderPath: string,
  deviceCodeCb?: (msg: string) => void
): Promise<GraphDriveItem[]> {
  const client = await graphClient(deviceCodeCb);
  try {
    const encodedPath = encodeURIComponent(folderPath);
    const url = `/drives/${driveId}/root:/${encodedPath}:/children`;
    return await getAllPages<GraphDriveItem>(client, url, {
      $select:
        "id,name,webUrl,size,createdDateTime,lastModifiedDateTime,folder,file,parentReference,createdBy,lastModifiedBy",
    });
  } catch (err) {
    handleGraphError(err);
  }
}

/** Get a single drive item by ID */
export async function getDriveItem(
  driveId: string,
  itemId: string,
  deviceCodeCb?: (msg: string) => void
): Promise<GraphDriveItem> {
  const client = await graphClient(deviceCodeCb);
  try {
    const response = await client.get<GraphDriveItem>(
      `/drives/${driveId}/items/${itemId}`
    );
    return response.data;
  } catch (err) {
    handleGraphError(err);
  }
}

/** Search for files/folders within a drive */
export async function searchDrive(
  driveId: string,
  query: string,
  deviceCodeCb?: (msg: string) => void
): Promise<GraphDriveItem[]> {
  const client = await graphClient(deviceCodeCb);
  try {
    return await getAllPages<GraphDriveItem>(
      client,
      `/drives/${driveId}/root/search(q='${encodeURIComponent(query)}')`,
      {
        $select:
          "id,name,webUrl,size,createdDateTime,lastModifiedDateTime,folder,file,parentReference",
      }
    );
  } catch (err) {
    handleGraphError(err);
  }
}

/** Get a temporary download URL for a file */
export async function getDownloadUrl(
  driveId: string,
  itemId: string,
  deviceCodeCb?: (msg: string) => void
): Promise<string> {
  const client = await graphClient(deviceCodeCb);
  try {
    const response = await client.get<GraphDriveItem>(
      `/drives/${driveId}/items/${itemId}`,
      {
        params: {
          $select: "id,name,@microsoft.graph.downloadUrl",
        },
      }
    );
    const url = response.data["@microsoft.graph.downloadUrl"];
    if (!url) throw new Error("No download URL available for this item.");
    return url;
  } catch (err) {
    handleGraphError(err);
  }
}

/** Get file content as text (for text-based files) */
export async function getFileContent(
  driveId: string,
  itemId: string,
  deviceCodeCb?: (msg: string) => void
): Promise<string> {
  const client = await graphClient(deviceCodeCb);
  try {
    const response = await client.get<string>(
      `/drives/${driveId}/items/${itemId}/content`,
      { responseType: "text" }
    );
    return response.data;
  } catch (err) {
    handleGraphError(err);
  }
}

/** List root children of a site's default document library */
export async function listSiteRootFiles(
  siteId: string,
  deviceCodeCb?: (msg: string) => void
): Promise<GraphDriveItem[]> {
  const client = await graphClient(deviceCodeCb);
  try {
    return await getAllPages<GraphDriveItem>(
      client,
      `/sites/${siteId}/drive/root/children`,
      {
        $select:
          "id,name,webUrl,size,createdDateTime,lastModifiedDateTime,folder,file,parentReference",
      }
    );
  } catch (err) {
    handleGraphError(err);
  }
}
