## SharePoint Site Downloader (Microsoft Graph)

Download entire SharePoint sites (all document libraries) via Microsoft Graph. Auth supports Device Code (delegated) and Client Credentials (application) flows.

### Features
- Generic: works with any SharePoint Online site URL
- Auth: MSAL Device Code or Client Credentials
- Traversal: Recursively downloads all document libraries (or filter by name)
- Resilient: Retries on throttling (HTTP 429/503), resumes partially downloaded files
- Preserves structure: Local folder tree mirrors SharePoint
- Includes: Site Pages, Site Assets, Style Library, and all nested content

### Prerequisites
- Python 3.9+
- A Microsoft Entra ID App Registration with Microsoft Graph permissions

### Quick Start

1) Clone and install

```bash
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
```

2) Create Azure Entra ID App Registration

- Go to Azure Portal → Microsoft Entra ID → App registrations → New registration
- Name: "SharePoint Downloader"; Supported account types: single tenant (or your choice)
- Note the Application (client) ID and Directory (tenant) ID

**Important**: Use Azure Portal (portal.azure.com), not Microsoft 365 admin center

3) Configure API permissions

For Device Code (delegated):
- Microsoft Graph → Delegated permissions: `Sites.Read.All`, `Files.Read.All`, `offline_access`
- Click "Grant admin consent" (required for org-wide sites)

For Client Credentials (application):
- Microsoft Graph → Application permissions: `Sites.Read.All`, `Files.Read.All`
- Add a client secret (Certificates & secrets → New client secret) and note the value
- Click "Grant admin consent"

4) Configure environment

Copy `.env.example` to `.env` and fill values:

```bash
cp env.example .env
```

Edit `.env` with your values:
```env
TENANT_ID=your-tenant-id-here
CLIENT_ID=your-client-id-here
CLIENT_SECRET=your-client-secret-here
SITE_URL=https://yourtenant.sharepoint.com/sites/YourSiteName
AUTH_FLOW=application
OUTPUT_DIR=./downloads
CONCURRENCY=4
```

5) Run the downloader

**Simple way (recommended):**
```bash
./run.sh
```

**Manual way:**
```bash
# Application auth (no prompts)
python -m sharepoint_downloader.cli \
  --site-url "https://yourtenant.sharepoint.com/sites/YourSiteName" \
  --output ./downloads \
  --auth application \
  --tenant-id "$TENANT_ID" \
  --client-id "$CLIENT_ID" \
  --client-secret "$CLIENT_SECRET"

# Device auth (requires browser sign-in)
python -m sharepoint_downloader.cli \
  --site-url "https://yourtenant.sharepoint.com/sites/YourSiteName" \
  --output ./downloads \
  --auth device \
  --tenant-id "$TENANT_ID" \
  --client-id "$CLIENT_ID"
```

### CLI Usage

```bash
python -m sharepoint_downloader.cli --help
```

Options:
- `--site-url`: Full SharePoint site URL
- `--output`: Local directory to write files
- `--library`: Optional library name filter (can be repeated); default: all
- `--auth`: `device` (default) or `application`
- `--tenant-id`, `--client-id`, `--client-secret`: Auth config (can also come from env)
- `--concurrency`: Parallel downloads (default 4)
- `--skip-existing`: Skip files that already exist with same size

### Notes
- Microsoft Graph is a REST API (not GraphQL). This tool uses Graph v1.0 endpoints.
- Minimum permissions depend on your data. Org-wide sites commonly require admin consent for `Sites.Read.All`.

### How it works (high level)
1) Resolve site ID from the URL via `GET /v1.0/sites/{hostname}:/sites/{path}`
2) List document libraries via `GET /v1.0/sites/{site-id}/drives`
3) Recursively enumerate folders/files via `GET /v1.0/drives/{drive-id}/items/{item-id}/children`
4) Download files via `GET /v1.0/drives/{drive-id}/items/{item-id}/content` with retries and chunking

### Troubleshooting
- 401/403: Verify permissions and admin consent; ensure correct auth flow
- 404 site not found: Check `SITE_URL` host and path
- Throttling: The downloader auto-retries with backoff; you can lower `--concurrency`

