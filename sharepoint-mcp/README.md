# SharePoint MCP Server

MCP server that connects **Foundry** (or any MCP client) to **Microsoft SharePoint** using the **authenticated user's OAuth credentials** via Microsoft Graph API.

> **No admin permissions required.** Uses Device Code Flow with delegated permissions — the user authenticates themselves and the app only accesses what they have permission to access.

---

## How It Works

```
Foundry / MCP Client
       │  stdio (MCP protocol)
       ▼
SharePoint MCP Server
       │  HTTPS + Bearer token
       ▼
Microsoft Graph API  ──►  SharePoint / OneDrive
```

Authentication uses **[Device Code Flow](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-device-code)**:
1. The server displays a URL and a short code
2. The user opens the URL in any browser, enters the code, and signs in with their Microsoft account
3. Tokens are cached locally (`~/.sharepoint-mcp/tokens.json`) and refreshed silently

---

## Prerequisites

- Node.js 18+
- A Microsoft Azure App Registration (**you can create this yourself without admin permissions**)

---

## Step 1 — Create Your Azure App Registration

You only need to do this once. **No admin consent is required** for the permissions below.

1. Go to [https://portal.azure.com](https://portal.azure.com) → **Azure Active Directory** → **App registrations** → **New registration**

2. Fill in:
   - **Name**: `SharePoint MCP` (or any name)
   - **Supported account types**: *Accounts in this organizational directory only* (for company SharePoint) OR *Accounts in any organizational directory* (for multi-tenant)
   - **Redirect URI**: Leave blank (Device Code Flow doesn't need one)

3. Click **Register**. Copy the **Application (client) ID** and **Directory (tenant) ID** — you'll need them.

4. Go to **Authentication** tab:
   - Enable **Allow public client flows** → set to **Yes**
   - Save

5. Go to **API Permissions** tab → **Add a permission** → **Microsoft Graph** → **Delegated permissions**:
   - `Files.Read.All` — Read files the user can access
   - `Sites.Read.All` — Read SharePoint sites the user can access
   - `User.Read` — Read basic user profile
   - `offline_access` — Maintain access (refresh tokens)

   Click **Add permissions**. (**No admin grant needed for these delegated permissions.**)

---

## Step 2 — Configure the Server

Copy the example config:

```bash
cp sharepoint-mcp.config.example.json sharepoint-mcp.config.json
```

Edit `sharepoint-mcp.config.json`:

```json
{
  "clientId": "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",
  "tenantId": "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
}
```

**Alternatively**, use environment variables:

```bash
export SHAREPOINT_CLIENT_ID="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
export SHAREPOINT_TENANT_ID="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
```

---

## Step 3 — Install and Build

```bash
cd sharepoint-mcp
npm install
npm run build
```

---

## Step 4 — Authenticate

Run the login script to complete the Device Code Flow:

```bash
npm run auth
```

Output example:
```
🔐 SharePoint Authentication Required

Visit: https://microsoft.com/devicelogin
Enter code: ABCD1234

Waiting for authentication...

✅ Authenticated successfully as: your.name@company.com
```

Tokens are stored in `~/.sharepoint-mcp/tokens.json` (mode 600, readable only by you).

To log out:
```bash
npm run auth:logout
```

---

## Step 5 — Connect from Foundry

Add the MCP server to your Foundry (or Claude Desktop) configuration:

```json
{
  "mcpServers": {
    "sharepoint": {
      "command": "node",
      "args": ["/absolute/path/to/sharepoint-mcp/dist/index.js"],
      "env": {
        "SHAREPOINT_CLIENT_ID": "your-client-id",
        "SHAREPOINT_TENANT_ID": "your-tenant-id"
      }
    }
  }
}
```

Or if using `tsx` directly (development):

```json
{
  "mcpServers": {
    "sharepoint": {
      "command": "npx",
      "args": ["tsx", "/absolute/path/to/sharepoint-mcp/src/index.ts"],
      "env": {
        "SHAREPOINT_CLIENT_ID": "your-client-id",
        "SHAREPOINT_TENANT_ID": "your-tenant-id"
      }
    }
  }
}
```

---

## Available MCP Tools

| Tool | Description |
|------|-------------|
| `whoami` | Show authenticated user. Triggers login if needed. |
| `list_sharepoint_sites` | List SharePoint sites you have access to |
| `get_sharepoint_site` | Get details of a specific site |
| `list_site_drives` | List document libraries within a site |
| `list_my_drives` | List your personal OneDrive drives |
| `list_site_files` | Browse root of a site's default document library |
| `list_files` | List files/folders in a drive (by item ID or path) |
| `get_file_info` | Get metadata for a file or folder |
| `search_files` | Full-text search within a drive |
| `get_download_url` | Get a temporary direct download URL |
| `read_file_content` | Read text content of a file |

---

## Typical Workflow in Foundry

```
1. whoami                          → confirms auth, shows user
2. list_sharepoint_sites           → find the site you want
3. list_site_drives <siteId>       → find the document library
4. list_files <driveId>            → browse the root folder
5. list_files <driveId> <folderId> → go into a subfolder
6. search_files <driveId> "budget" → search for specific files
7. read_file_content <driveId> <itemId>  → read a text file
8. get_download_url <driveId> <itemId>   → get download link
```

---

## Security Notes

- Tokens are stored in `~/.sharepoint-mcp/tokens.json` with `chmod 600` (only readable by your user)
- Device Code Flow is a **public client** flow — no client secret is stored anywhere
- The server accesses **only what your user account can access** — no elevated privileges
- Refresh tokens allow silent renewal; run `npm run auth:logout` to invalidate them locally

---

## Troubleshooting

**"Missing SharePoint OAuth configuration"**
→ Set `SHAREPOINT_CLIENT_ID` and `SHAREPOINT_TENANT_ID` env vars or create `sharepoint-mcp.config.json`

**"Allow public client flows" error**
→ In Azure portal → App Registration → Authentication → Enable "Allow public client flows"

**"AADSTS50059: No tenant-identifying information"**
→ Use your specific tenant ID instead of `common` or `organizations`

**Sites.Read.All returns empty**
→ Try searching: `list_sharepoint_sites` with a search term, or use `list_site_files` directly with a known site ID

**Token expired / re-authentication needed**
→ The server refreshes tokens silently. If it fails, it will prompt Device Code Flow again automatically.
