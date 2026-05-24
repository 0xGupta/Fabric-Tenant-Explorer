# Fabric Tenant Explorer

> An interactive graph-based topology explorer for Power BI and Microsoft Fabric tenant administrators.

![Demo](demo/demo.gif)

---

## What Is This?

Fabric Tenant Explorer is a lightweight, open-source admin tool that gives you a visual map of your entire Power BI / Microsoft Fabric tenant. A Python script exports your tenant metadata — workspaces, semantic models, reports, apps, capacities, refresh health, and Fabric items — into a structured JSON snapshot. A single self-contained HTML file reads that snapshot and renders an interactive force-directed graph you can explore, drill into, and share with your team.

No servers. No databases. No Fabric capacity required. Just Python, a browser, and your admin credentials.

---

## Why Build This When FUAM Exists?

[FUAM (Fabric Unified Admin Monitoring)](https://github.com/microsoft/fabric-toolbox/tree/main/monitoring/fabric-unified-admin-monitoring) is an excellent open-source project by Microsoft cloud architects. It solves the data collection and long-term retention problem well. If your organisation has Fabric capacity and wants deep historical analytics on usage, capacity consumption, and activity logs — FUAM is the right tool and you should deploy it.

This project exists because FUAM and Fabric Tenant Explorer solve fundamentally different problems.

| | FUAM | Fabric Tenant Explorer |
|---|---|---|
| **What it is** | A full monitoring pipeline + Power BI reports | A visual topology explorer |
| **Primary output** | Tabular reports inside Power BI | Interactive graph in a browser |
| **Infrastructure needed** | Fabric capacity + Lakehouse + pipelines | None — a Python script and a browser |
| **SKU requirement** | Requires F-SKU (Fabric capacity) | Works on any SKU including shared |
| **Setup time** | Up to a day | Under 30 minutes |
| **Data retention** | Long-term historical (solves 90-day limitation) | Point-in-time snapshots |
| **Lineage view** | Not yet implemented (their stated gap) | Visual lineage diagram per workspace |
| **Topology view** | No — you cannot "walk" your tenant visually | Yes — the core feature |
| **Personal/shared workspaces** | Limited coverage | Configurable via flag |

FUAM explicitly acknowledged lineage visualisation as a missing feature. That is the primary thing this project delivers. The two tools are complementary — if you have FUAM, you can point Fabric Tenant Explorer at the same tenant and gain the visual layer FUAM doesn't provide.

---

## Features

- **Interactive tenant graph** — force-directed layout, nodes sized by artifact count, coloured by capacity tier (Fabric / Premium / Shared / Embedded)
- **Drill-down panels** — click any workspace to see members, reports, models, apps, Fabric items, and a lineage diagram
- **Refresh health dashboard** — per semantic model: last status, success rate, average duration, schedule, error detail
- **Audit flags** — orphaned models, workspaces with no admin, items missing sensitivity labels, personal gateway usage
- **Snapshot comparison** — diff two exports to see what changed between runs
- **Fabric-aware** — detects tenant type automatically (pure Power BI, hybrid, Fabric-first) and adjusts collection accordingly
- **Zero infrastructure** — output is a folder; the viewer is a single HTML file that works offline

---

## Prerequisites

### For the export script

- Python 3.8 or later
- A Power BI **Fabric Administrator** role (or Global Administrator)
- An Azure App Registration (for service principal / scheduled runs) — see setup below
- The following enabled in **Power BI Admin Portal → Tenant Settings → Admin API settings**:
  - *Allow service principals to use read-only admin APIs* — required for SP auth
  - *Enhance admin APIs responses with detailed metadata* — required for Scanner API / lineage

### For the viewer

- Any modern browser (Chrome, Edge, Firefox, Safari)
- The JSON snapshot produced by the export script (or the included demo snapshot)

---

## Local Setup

### 1. Clone the repository

```bash
git clone https://github.com/your-org/fabric-tenant-explorer
cd fabric-tenant-explorer
```

### 2. Install Python dependencies

```bash
pip install -r requirements.txt
```

### 3. Configure credentials

```bash
cp .env.example .env
```

Edit `.env`:

```env
TENANT_ID=your-azure-ad-tenant-id
CLIENT_ID=your-app-registration-client-id
CLIENT_SECRET=your-client-secret        # omit this line to use interactive device code flow
```

If you omit `CLIENT_SECRET`, the script will use **Device Code Flow** — you will be prompted to open a browser, enter a code, and sign in with your admin account. This is the easiest way to get started.

### 4. Run the export

```bash
# Basic run — interactive auth, all active workspaces
python export_tenant.py

# With service principal, verbose output
python export_tenant.py --verbose

# Include personal workspaces and refresh history
python export_tenant.py --include-personal --verbose

# Test against a single workspace first
python export_tenant.py --workspace-id "your-workspace-guid" --verbose

# Skip Scanner API for a faster run (no lineage data)
python export_tenant.py --no-scanner
```

Output is written to `exports/tenant-snapshot-YYYY-MM-DD.json`.

### 5. Open the viewer

Open `viewer/index.html` in your browser and drop the exported JSON onto the drop zone. That is it — no web server needed.

To try it without running the export first:

```
Drop sample-data/demo-snapshot.json onto the viewer
```

---

## CLI Reference

| Flag | Default | Description |
|---|---|---|
| `--output-dir PATH` | `./exports` | Where to write the JSON snapshot |
| `--tenant-id TEXT` | from `.env` | Azure AD tenant ID |
| `--client-id TEXT` | from `.env` | App registration client ID |
| `--client-secret TEXT` | from `.env` | Client secret — triggers SP auth |
| `--include-personal` | off | Include personal (My Workspace) workspaces |
| `--include-deleted` | off | Include deleted workspaces |
| `--no-fabric` | off | Skip Fabric items API calls |
| `--no-scanner` | off | Skip Scanner API (faster, no lineage) |
| `--workspace-id TEXT` | all | Export a single workspace only (for testing) |
| `--verbose` | off | Print each API URL as it is called |

---

## Azure App Registration Setup

### Creating the App Registration

1. Go to [Azure Portal](https://portal.azure.com) → **Microsoft Entra ID** → **App registrations** → **New registration**
2. Name it something like `fabric-tenant-explorer`
3. Select **Accounts in this organizational directory only**
4. No redirect URI needed for service principal auth
5. Click **Register**

### Adding API Permissions

1. Go to **API permissions** → **Add a permission** → **Power BI Service**
2. Select **Application permissions**
3. Add: `Tenant.Read.All`
4. Click **Grant admin consent** (requires Global Admin)

### Creating a Client Secret

1. Go to **Certificates & secrets** → **New client secret**
2. Set an appropriate expiry (recommend 12 months, add a calendar reminder to rotate)
3. Copy the secret value immediately — it is only shown once

### Enabling in Power BI Admin Portal

Both of these must be enabled for the script to work with a service principal:

1. Go to [Power BI Admin Portal](https://app.powerbi.com/admin-portal/tenantSettings)
2. **Tenant Settings → Developer settings**
   - *Allow service principals to use Power BI APIs* → Enabled → apply to security group containing your SP
3. **Tenant Settings → Admin API settings**
   - *Allow service principals to use read-only admin APIs* → Enabled
   - *Enhance admin APIs responses with detailed metadata* → Enabled (for lineage)

---

## Deploying to Azure (Scheduled Exports)

For teams that want the snapshot refreshed automatically without anyone running a script manually, here is a secure Azure setup using least-privilege principles.

### Architecture

```
Azure Key Vault  ←  stores CLIENT_SECRET
      ↓
Azure Container Instance (or Azure Function)
      ↓ runs export_tenant.py on schedule
      ↓
Azure Blob Storage  ←  stores tenant-snapshot-YYYY-MM-DD.json
      ↓
Azure Static Web App  ←  hosts viewer/index.html
      ↓ reads JSON from Blob via SAS URL
Browser
```

### Step 1 — Store secrets in Key Vault

```bash
az keyvault create --name kv-fabric-explorer --resource-group rg-fabric-explorer
az keyvault secret set --vault-name kv-fabric-explorer --name CLIENT-SECRET --value "your-secret"
az keyvault secret set --vault-name kv-fabric-explorer --name CLIENT-ID --value "your-client-id"
az keyvault secret set --vault-name kv-fabric-explorer --name TENANT-ID --value "your-tenant-id"
```

### Step 2 — Create a Storage Account for snapshots

```bash
az storage account create \
  --name safabricexplorer \
  --resource-group rg-fabric-explorer \
  --sku Standard_LRS

az storage container create \
  --account-name safabricexplorer \
  --name snapshots \
  --public-access off        # private — access via SAS token only
```

### Step 3 — Deploy as an Azure Container Instance

Create a `Dockerfile`:

```dockerfile
FROM python:3.11-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install -r requirements.txt
COPY export_tenant.py .
CMD ["python", "export_tenant.py", "--no-scanner"]
```

Pass secrets from Key Vault as environment variables via a managed identity — never hardcode them in the container definition.

### Step 4 — Schedule with Azure Container Apps Jobs

```bash
az containerapp job create \
  --name fabric-explorer-export \
  --resource-group rg-fabric-explorer \
  --trigger-type Schedule \
  --cron-expression "0 2 * * *" \    # 2am daily
  --image your-registry/fabric-explorer:latest
```

### Step 5 — Host the viewer on Azure Static Web Apps

```bash
az staticwebapp create \
  --name swa-fabric-explorer \
  --resource-group rg-fabric-explorer \
  --source ./viewer \
  --location eastus
```

In the viewer, configure the `?data=` URL parameter to point to a Blob Storage SAS URL so it loads the latest snapshot automatically.

### Security notes for Azure deployment

- Use a **Managed Identity** for the container — it can fetch secrets from Key Vault without any credentials in the container
- The Blob Storage container should be **private** — generate time-limited SAS tokens for the viewer to read the JSON
- Restrict the Static Web App with **Azure AD authentication** if this should only be accessible to admins
- Set a **secret rotation policy** — the client secret on your App Registration will expire; rotating it should update Key Vault only, no code changes required
- Enable **Azure Monitor** on the Container App Job to alert on failed export runs

---

## Known Limitations and API Nuances

Understanding these before you use the tool will save confusion.

### No admin API for refresh history

There is no `GET /admin/datasets/{id}/refreshes` endpoint. Microsoft's admin APIs do not expose refresh history at the tenant level. This is a [known gap raised by the community](https://community.fabric.microsoft.com/t5/Fabric-Ideas/REST-API-Get-Refresh-History-As-Admin/idi-p/4539100).

The script works around this in two ways:

1. **Refreshables API** (`GET /admin/capacities/refreshables`) — works for datasets on dedicated capacity (F-SKU and P-SKU). Returns last refresh status, schedule, failure count, average duration, and refresh history summary. This is the primary source.

2. **Group endpoint fallback** (`GET /groups/{id}/datasets/{id}/refreshes`) — used for shared capacity datasets as a best-effort call. This is not an admin endpoint; it requires the service principal to have write access to the workspace. Expect 403s and handle them gracefully — the script does.

If `refreshHealth.source` shows `"unavailable"` in the viewer, the dataset is on shared capacity and neither approach returned data.

### Refreshables API only covers dedicated capacity

Datasets on **shared capacity** (free tier, no capacity assigned) do not appear in the Refreshables API at all. Refresh health will show as unavailable for these. This is a platform limitation, not a bug in this tool.

### Scanner API requires tenant settings enabled

The lineage data (upstream dataflows, datasource connections) comes from the Scanner API (`POST /admin/workspaces/getInfo`). This only returns enriched metadata if **Enhance admin APIs responses with detailed metadata** is enabled in the Power BI Admin Portal. If this setting is off, the script skips the Scanner API and logs a warning. Workspaces will still export correctly — just without lineage detail.

### Fabric items only exist on F-SKU workspaces

Lakehouses, Warehouses, Notebooks, Pipelines, Eventhouses, and other Fabric-native items are only available in workspaces assigned to Fabric capacity (F-SKU). The script detects this automatically from the `capacityTier` field and skips the Fabric API for non-Fabric workspaces. In the viewer, the Objects tab shows a notice explaining this when a workspace does not have Fabric enabled.

### The `$expand` endpoint has strict rate limits

`GET /admin/groups?$expand=users,reports,datasets` is limited to **50 requests per hour or 15 per minute**, and has a hard **30-second timeout** per request. For large tenants (hundreds of workspaces), the script uses conservative batching and respects `Retry-After` headers. Expect the export to take 3–10 minutes on a large tenant.

### Apps GetAppsAsAdmin is occasionally flaky

The `GET /admin/apps` endpoint has been reported to fail intermittently with aggregate errors even with correct permissions. If you see this, ensure the service principal is in the security group allowed to use Power BI admin APIs (not just granted the API permission — both are required). The script retries this call automatically.

### Personal workspaces are excluded by default

Personal workspaces (`type == "PersonalGroup"`) are excluded unless you pass `--include-personal`. They are excluded by default because tenants with hundreds of users will have hundreds of personal workspaces, which significantly increases export time and rarely provides actionable admin insight.

### Sensitivity label data availability

Sensitivity label information on reports and semantic models is returned by the Scanner API when it is enabled. If the Scanner API is skipped (`--no-scanner`), sensitivity label fields will be null and the audit flag for unlabeled items will not be reliable.

---

## Tenant Type Compatibility

The script detects your tenant type automatically and adjusts its behaviour:

| Tenant type | Workspaces | Refresh health | Fabric items | Lineage |
|---|---|---|---|---|
| Shared capacity only | ✓ All workspaces | ⚠ Best-effort via group endpoint | ✗ Not applicable | ✓ If Scanner enabled |
| Premium (P-SKU) | ✓ All workspaces | ✓ Via Refreshables API | ✗ Not applicable | ✓ If Scanner enabled |
| Fabric (F-SKU) | ✓ All workspaces | ✓ Via Refreshables API | ✓ Full inventory | ✓ If Scanner enabled |
| Hybrid (mixed SKUs) | ✓ All workspaces | ✓ Dedicated + fallback | ✓ F-SKU workspaces only | ✓ If Scanner enabled |

---

## Project Structure

```
/
├── export_tenant.py        Python export script
├── requirements.txt        Python dependencies
├── .env.example            Credential template (committed)
├── .env                    Your credentials (gitignored)
├── exports/
│   └── .gitkeep            Snapshots written here (gitignored)
├── viewer/
│   └── index.html          Self-contained interactive viewer
├── sample-data/
│   └── demo-snapshot.json  Realistic mock data for testing
└── README.md
```

---

## Relationship to FUAM

If your organisation deploys FUAM in future, this tool remains useful. FUAM stores data in a Fabric Lakehouse — you could extend the export script to query FUAM's Lakehouse tables via the SQL analytics endpoint instead of hitting the REST APIs directly, giving you richer historical data in the same visual explorer. The viewer does not care where the JSON came from.

---

## Contributing

Contributions welcome. Priority areas:

- Additional Fabric item types as the platform adds them (Real-Time Dashboards, AI Skills, etc.)
- Azure deployment templates (Bicep/Terraform)
- Improved lineage graph using Scanner API data
- Dataflow Gen2 datasource extraction
- Export to CSV / Excel from the viewer

Please open an issue before submitting a large PR so we can discuss the approach.

---

## License

MIT