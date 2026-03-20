export interface GraphSite {
  id: string;
  name: string;
  displayName: string;
  webUrl: string;
  description?: string;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
}

export interface GraphDrive {
  id: string;
  name: string;
  driveType: "personal" | "business" | "documentLibrary";
  webUrl: string;
  description?: string;
  quota?: {
    used: number;
    remaining: number;
    total: number;
    state: string;
  };
}

export interface GraphDriveItem {
  id: string;
  name: string;
  webUrl: string;
  size?: number;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  createdBy?: { user?: { displayName: string; email?: string } };
  lastModifiedBy?: { user?: { displayName: string; email?: string } };
  parentReference?: {
    driveId: string;
    driveType: string;
    id: string;
    path: string;
    siteId?: string;
  };
  folder?: { childCount: number };
  file?: {
    mimeType: string;
    hashes?: { quickXorHash?: string; sha1Hash?: string };
  };
  "@microsoft.graph.downloadUrl"?: string;
}

export interface GraphListResponse<T> {
  value: T[];
  "@odata.nextLink"?: string;
}

export interface SearchResult {
  hitsContainers?: Array<{
    hits?: Array<{
      hitId: string;
      rank: number;
      resource: {
        "@odata.type": string;
        id?: string;
        name?: string;
        webUrl?: string;
        lastModifiedDateTime?: string;
        size?: number;
      };
    }>;
    total?: number;
  }>;
}
