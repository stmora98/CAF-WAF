# Azure WAF/CAF Workshop Discovery Toolkit

A comprehensive suite of PowerShell scripts + Python dashboard agent for **Azure Well-Architected Framework (WAF)** and **Cloud Adoption Framework (CAF)** workshop preparation.

**One launcher → seven assessment phases → one consolidated dashboard.**

```
powershell/Launch-AzureWorkshop.ps1 → generate-dashboard.py → WAF_Dashboard.html
```

Point it at a tenant (single subscription or up to ~250), sign in with your own account, and it produces an interactive HTML dashboard scored against the five WAF pillars — no infrastructure to deploy, no Service Principal, no changes made to your environment (every query is read-only).

## Before you start

### 1. Where to install it

Copy or clone this whole folder onto your **local `C:\` drive**, for example `C:\AzureWorkshop-Toolkit`. Avoid running it from `Desktop`, `Documents`, or any path under `OneDrive` — those are commonly synced, and OneDrive can lock or partially encrypt the Excel files while the scripts are still writing to them, which breaks the dashboard step.

- **Cloned with git:** you're done, skip to step 2 below.
- **Downloaded as a ZIP from GitHub:** after extracting, right-click the extracted folder → **Properties** → check **Unblock** (Windows marks files downloaded from the internet as untrusted, which can block the scripts from running) → **OK**.

### 2. Roles and permissions you need

You sign in with your **own Azure AD account** — no Service Principal or app registration required.

**Minimum required (the toolkit will not produce useful results without this):**

| Role | Scope | Why |
|---|---|---|
| `Reader` | Every subscription you want assessed, or a Management Group above them | Lets Resource Graph, Governance, and Checklist scans read resources, policies, and role assignments |

**Optional — each unlocks one extra data source. Skipping any of these is fine: the toolkit reports the gap in the workbook/dashboard instead of failing.**

| Feature | Role / permission needed | What you get |
|---|---|---|
| Cost data (Advisor reservation recs, FinOps actual cost & budgets) | `Cost Management Reader` on each subscription | Real spend by service, configured budgets, reservation/savings plan recommendations |
| Reservation utilization | `Billing Reader` at the billing account (tenant) scope | Utilization % of your existing Reserved Instances |
| Key Vault secret/certificate expiration | Key Vault data-plane **Get** permission on each vault (access policy, or the `Key Vault Secrets User`/`Key Vault Certificates User` RBAC roles) | List of secrets/certificates nearing expiry |
| Defender XDR incidents & alerts | Microsoft Graph delegated scopes `SecurityIncident.Read.All` + `SecurityAlert.Read.All`, plus one of: Security Reader, Global Reader, Security Operator, Security Administrator | Recent security incidents and alerts |
| App credential expiry & guest users | Microsoft Graph delegated scopes `Application.Read.All` + `User.Read.All`, plus one of: Global Reader, Directory Reader, Cloud Application Administrator, Application Administrator | Expiring app registration secrets/certs, guest (B2B) account list |
| Defender for Endpoint data | A Defender for Endpoint license and API access (`Machine.Read.All`, `SecurityRecommendation.Read.All`, `Vulnerability.Read.All`) | Onboarded devices, endpoint recommendations, vulnerabilities |

Missing an optional permission never stops the run — check the `SourceStatus` sheet in `05_Security/AzureSecurity.xlsx` afterward to see exactly what was and wasn't collected.

### 3. What gets installed automatically

The launcher installs everything else for you the first time it runs — you don't need to prepare these yourself:

| Requirement | How it's handled |
|---|---|
| PowerShell 7 | **You must install this yourself** — [aka.ms/powershell](https://aka.ms/powershell) |
| Az PowerShell modules (`Az.Accounts`, `Az.Resources`, `Az.ResourceGraph`, `Az.Monitor`, `ImportExcel`) | Auto-installed for your user on first run |
| `Microsoft.Graph.Authentication` | Auto-installed before the permissions screen unless `-SkipGraphSecurity`; Graph sign-in requests the delegated scopes listed above |
| Python 3.9+ | Pre-installed in Azure Cloud Shell; install separately for local Windows runs ([python.org](https://www.python.org/downloads/)). The launcher rejects older interpreters and skips invalid Windows Store aliases. |
| `openpyxl` (Python package) | Auto-installed by the launcher when Python is found |

The toolkit suppresses Az.Monitor's advance breaking-change notices only for its current PowerShell process. Operational warnings and errors remain visible, and your persistent Azure PowerShell configuration is not changed.

Python code targets **3.9 and later**. Dashboard f-string expressions avoid syntax that only became valid in Python 3.12. To install the optional Python collector dependencies into a specific environment, use that interpreter with `python -m pip install -r python/requirements.txt`; the dashboard itself needs `openpyxl` (and `xlrd` only for legacy `.xls` input). Run Python regressions with:

```powershell
python -m unittest discover -s tests -q
```

Compatibility checks include Python 3.9 grammar, pre-3.12 f-string restrictions, and offline imports. These checks supplement, but do not replace, running the suite on an actual Python 3.9 interpreter. The current change was runtime-tested on Python 3.13.15; Python 3.9 dependency resolution and static compatibility checks passed, but no usable 3.9 runtime was available locally.

## How to run it

### Offline demo

Open [`demo/WAF_Dashboard.html`](demo/WAF_Dashboard.html) directly in a browser. This self-contained demo fills all seven dashboard views with three artificial subscriptions, synthetic resource inventory, costs, budgets, savings, metrics, backup coverage, governance, security, identity, action items and historical progress. The page is explicitly marked **DEMO** and includes its chart library and images. No Python, Azure sign-in or assessment exports are needed. Resource links refer only to fictitious IDs.

### Option A — Windows, local (recommended)

1. Confirm the toolkit lives under `C:\` (see [Where to install it](#1-where-to-install-it) above) and [PowerShell 7](https://aka.ms/powershell) is installed.
2. Double-click **[`Start-AzureWorkshop.cmd`](Start-AzureWorkshop.cmd)**.
3. The **first screen is Local prerequisites (1/2)**: PowerShell version (7.0+), Python version (3.9+), `openpyxl`, and required PowerShell modules, with status and remediation for each. This also opens using built-in Windows PowerShell when PowerShell 7 is missing. **Continue** is disabled if a required runtime is missing/unsupported; use **Recheck** after fixing it (reopen the launcher after changing PATH). Missing modules/packages are marked for automatic installation after confirmation; installation/import failures stop the run. No installation or Azure sign-in happens before this screen.
4. After confirming, dependencies are installed if needed and Azure sign-in appears. Pick the account that has the roles listed above.
5. Select one or more subscriptions in the workshop's graphical picker. The **Permissions (2/2)** screen then checks effective core read permissions on each subscription, cost-query permission (unless `-SkipFinOps`), active Entra role claims, Graph delegated consent, and small read-only Graph API probes. Graph may prompt for sign-in/admin consent here; its account and tenant must match Azure. Required read-access failures or unverifiable results block the assessment; optional gaps do not. Missing role claims alone are a warning, not proof of missing access (activate PIM roles and sign in again when needed). Key Vault data-plane, billing-account and Defender for Endpoint access/licensing are explicitly marked as not verified until collection. **Recheck**, **Continue**, and **Cancel** are available. Cloud Shell/non-Windows sessions use equivalent console checks. Previous output is only archived/removed after both screens are confirmed; cancelling preserves it.
6. Watch the console — it prints `PHASE 1/7` through `PHASE 7/7` as it works. Leave the window open until the **ASSESSMENT SUMMARY** appears, then review its errors and missing-data sections.
7. When there are no failed phases, the dashboard opens automatically in your browser. You can reopen a generated dashboard any time from `AzureWorkshop\07_Dashboard\WAF_Dashboard.html`.

Need a faster first pass, or want to skip an optional phase? Double-clicking can't pass parameters — instead open a PowerShell 7 window in this folder and run it directly, e.g. `./powershell/Launch-AzureWorkshop.ps1 -SkipMetrics` (see [Parameters](#launch-azureworkshopps1) below for the full list of flags).

### Option B — Azure Cloud Shell

1. Go to [shell.azure.com](https://shell.azure.com) (or the Cloud Shell icon in the Azure Portal) and choose **PowerShell**.
2. Upload every file in this folder (use the upload icon in the Cloud Shell toolbar), keeping the `powershell/` and `checklists/` subfolders intact.
3. Run the launcher:
   ```powershell
   ./powershell/Launch-AzureWorkshop.ps1
   ```
4. Generate the dashboard once it finishes:
   ```powershell
   python3 generate-dashboard.py ~/AzureWorkshop
   ```
5. Download `07_Dashboard/WAF_Dashboard.html` (and ideally the whole output folder) using the Cloud Shell download button, then open it in your browser.

## How long does it take

Every phase paginates fully and retries automatically on Azure throttling, so runtime scales with how much you're scanning rather than stopping early. Rough guidance:

| Environment size | Subscriptions | Typical total time |
|---|---|---|
| Small | 1–5 | ~10–15 minutes |
| Medium | 5–50 | ~20–45 minutes |
| Large | 50–250 | ~1–3+ hours |

The **Metrics phase is almost always the bottleneck** — it queries Azure Monitor per resource (VMs, SQL databases, App Service plans, storage accounts), so it scales with resource count, not just subscription count. Use `-SkipMetrics` for a faster first pass if you only need inventory, Advisor, governance, security, and checklist findings.

| Phase | Script | Typical duration |
|---|---|---|
| 1. Resource Discovery | `Invoke-AzureDiscovery-CloudShell.ps1` | ~1 min |
| 2. Advisor Recommendations | `Invoke-AzureAdvisor-CloudShell.ps1` | ~30 sec |
| 2b. FinOps Extended | `Invoke-AzureFinOps-CloudShell.ps1` | ~1–3 min |
| 3. Metrics & Right-Sizing | `Invoke-AzureMetrics-CloudShell.ps1` | ~3–10 min per 100 resources |
| 4. Governance Visualizer | `Invoke-AzureGovernanceViz-CloudShell.ps1` | ~2 min |
| 5. Security Assessment | `Invoke-AzureSecurity-CloudShell.ps1` | ~1–3 min |
| 6. Review Checklists | `Invoke-AzureChecklists-CloudShell.ps1` | ~2–5 min |
| 7. Dashboard generation | `generate-dashboard.py` | ~5 sec |

> **No Service Principal required.** Everything runs under your logged-in user context. Defender for Cloud posture is the baseline; unavailable optional security sources are recorded in `SourceStatus` without aborting the assessment.

### Collection performance and concurrency

Collection keeps the same subscription scope, queries, worksheet schemas, permissions, and optional-source behavior. It does not enable a reduced-coverage "fast scan".

- **Discovery, Advisor, FinOps, Governance, and Security posture:** independent Resource Graph queries run in bounded workers. Every query follows its own continuation tokens, keeps page order, and retains its original failure handling. Conditional/fallback queries are not executed speculatively.
- **Advisor and FinOps REST:** per-subscription cost, budget, and reservation requests run concurrently. Both top-level `nextLink` and Cost Management `properties.nextLink` are followed, without flattening cost row arrays.
- **Key Vault:** vaults are queried concurrently; secret and certificate metadata remain separate. A denied secret listing does not discard certificate results. No secret values are requested.
- **Metrics:** resource-level Azure Monitor and diagnostic-setting calls run concurrently. Compatible metrics are batched into one request; if a batch is unsupported, the collector retries the individual metrics instead of dropping them. Output order and the six metric worksheet schemas are retained.
- **Python collectors:** share bounded I/O workers, thread-local service clients, serialized credential access, and single-flight query caching. Subscription metadata is reused by the launcher, and workbook writes stay serialized.
- **Subscription metadata** is reused within Advisor/FinOps instead of being enumerated again for every export.
- **Large result sets** use linear-time page accumulation. The launcher inspects each workbook through one open Excel package rather than reloading it for every worksheet.
- Excel writes remain sequential, phases remain ordered, and workers never change the shared Azure context. Interactive sign-ins are not run in parallel. Query caches exist only within the current phase/run; old assessment results are not reused.

The shared PowerShell and Python collectors default to **4** simultaneous requests. PowerShell checklist queries retain their existing default of **16**. To override these defaults, set `AZWORKSHOP_COLLECTION_THROTTLE` to an integer from **1 to 16** before starting the launcher:

```powershell
$env:AZWORKSHOP_COLLECTION_THROTTLE = '4'
.\powershell\Launch-AzureWorkshop.ps1
# Use '1' for sequential execution when comparing results or diagnosing throttling.
```

PowerShell metrics can override that setting with `AZWORKSHOP_METRICS_THROTTLE`; Python collectors can override it with `AZWORKSHOP_WORKERS`. Invalid settings fail explicitly rather than silently changing the requested concurrency.

Copy `powershell/Workshop.Collection.ps1` together with the collector scripts to enable shared concurrency. Pasting a standalone collector without this helper retains its sequential fallback. Concurrency changes latency, not access rights; a heavily throttled tenant may benefit from a lower limit.

Offline regression/performance checks use simulated I/O, not customer Azure data:

```powershell
pwsh -NoProfile -File ./tests/Test-WorkshopPreflight.ps1
pwsh -NoProfile -File ./tests/Test-CollectionPerformance.ps1
pwsh -NoProfile -File ./tests/Test-MetricsCollection.ps1
pwsh -NoProfile -File ./tests/Test-WorkshopReporting.ps1
python -m unittest discover -s tests -q
```

These checks verify parallel/sequential result equivalence, full pagination, duplicate-query elimination, bounded overlap, retries, permission failures, and preservation of partial Key Vault results. Their timing figures are synthetic benchmarks, not a promise of a particular speedup against Azure.

The preflight test is offline and verifies runtime/dependency statuses, effective permission checks, Graph/Entra gaps, startup blocking, and preservation of previous output. Add `-Gui` on Windows to exercise the actual prerequisite window and its Recheck/Continue controls.

The permissions screen lists each Entra role individually: **Security Reader**, **Global Reader**, **Security Operator**, **Security Administrator**, **Directory Readers**, **Cloud Application Administrator**, **Application Administrator**, and **Global Administrator**. Each row shows its role ID, feature and **YES** (active role confirmed), **NO** (not present in the current active-role claims), or **UNKNOWN** (token/claims unavailable). NO does not exclude an assigned but inactive/PIM-eligible role; activate it and sign in again if necessary. These are alternative roles, not a requirement to hold every role. Do not grant Global Administrator for the toolkit; the screen only recognizes an existing assignment. Graph read-only probes remain the effective-access check.

## Architecture

```
┌─────────────────────────────────────────────────────────────┐
│                  Launch-AzureWorkshop.ps1                    │
│                    (Master Launcher)                         │
├─────────────────────────────────────────────────────────────┤
│                                                             │
│  Phase 1               Phase 2              Phase 3         │
│  ┌──────────────┐     ┌──────────────┐    ┌──────────────┐ │
│  │ Discovery    │     │ Advisor      │    │ Metrics      │ │
│  │ (ARG queries)│     │ (By pillar)  │    │ (Right-size) │ │
│  └──────┬───────┘     └──────┬───────┘    └──────┬───────┘ │
│         │                    │                    │         │
│         ▼                    ▼                    ▼         │
│  01_Discovery/        02_Advisor/          03_Metrics/      │
│  AzureDiscovery.xlsx  AzureAdvisor.xlsx    AzureMetrics.xlsx│
│                                                             │
│  Phase 4                                                    │
│  ┌──────────────────────────────────────────────────┐       │
│  │ Governance Visualizer (Lite)                     │       │
│  │ → Interactive HTML + Excel                       │       │
│  └──────────────────┬───────────────────────────────┘       │
│                     ▼                                       │
│              04_Governance/                                  │
│              AzureGovernance.html + .xlsx                    │
│                                                             │
│  Phase 5                                                    │
│  ┌──────────────────────────────────────────────────┐       │
│  │ Security Assessment                              │       │
│  │ → CSPM/MCSB + Defender XDR + Endpoint           │       │
│  └──────────────────┬───────────────────────────────┘       │
│                     ▼                                       │
│              05_Security/                                    │
│              AzureSecurity.xlsx                              │
│                                                             │
│  Phase 6                                                    │
│  ┌──────────────────────────────────────────────────┐       │
│  │ Review Checklists (Azure/review-checklists)      │       │
│  │ → Community WAF checks via Resource Graph        │       │
│  └──────────────────┬───────────────────────────────┘       │
│                     ▼                                       │
│              06_Checklists/                                  │
│              AzureChecklists.xlsx                            │
└─────────────────────────────────────────────────────────────┘
                          │
                          ▼
┌─────────────────────────────────────────────────────────────┐
│              generate-dashboard.py                           │
│              (Python Analysis Agent)                         │
├─────────────────────────────────────────────────────────────┤
│  • Reads all Excel outputs                                  │
│  • Scores each WAF pillar (0-100)                          │
│  • Generates prioritized action items                       │
│  • Produces consolidated HTML dashboard                     │
└──────────────────────────┬──────────────────────────────────┘
                           ▼
                    07_Dashboard/
                    WAF_Dashboard.html
```

## Scripts

| File | Purpose |
|---|---|
| `powershell/Launch-AzureWorkshop.ps1` | Master launcher — calls all scripts sequentially |
| `powershell/Invoke-AzureDiscovery-CloudShell.ps1` | Resource inventory via ARG (23 categories) |
| `powershell/Invoke-AzureAdvisor-CloudShell.ps1` | Advisor recommendations by WAF pillar |
| `powershell/Invoke-AzureFinOps-CloudShell.ps1` | Extended cost data: actual spend, budgets, reservation utilization, waste findings |
| `powershell/Invoke-AzureMetrics-CloudShell.ps1` | Right-sizing via Azure Monitor metrics |
| `powershell/Invoke-AzureGovernanceViz-CloudShell.ps1` | Governance HTML (AzGovViz-style) |
| `powershell/Invoke-AzureSecurity-CloudShell.ps1` | Defender for Cloud CSPM/MCSB, Defender XDR, and Endpoint export |
| `powershell/Invoke-AzureChecklists-CloudShell.ps1` | Community WAF checks from [Azure/review-checklists](https://github.com/Azure/review-checklists) (vendored locally, no network needed) via Resource Graph |
| `generate-dashboard.py` | Consolidated dashboard with scoring + action items |

See [How long does it take](#how-long-does-it-take) above for per-phase duration estimates.

## Output Structure

By default, results land in an `AzureWorkshop` folder at the repository root (pass `-OutputDir` to change this, or `-KeepPrevious` to archive rather than overwrite a prior run). Both the PowerShell and Python launchers use this same location, so `AzureWorkshop.history.json` at the repository root tracks progress across runs from either launcher:

```
AzureWorkshop.history.json                 # Shared score/action history for both launchers
AzureWorkshop/
├── 01_Discovery/
│   └── AzureDiscovery.xlsx          # 23 tabs: VMs, VNets, Storage, DBs, etc.
├── 02_Advisor/
│   ├── AzureAdvisor.xlsx            # 8 tabs: By pillar + summaries
│   └── AzureFinOps.xlsx             # Actual cost, budgets, reservation utilization, waste findings
├── 03_Metrics/
│   └── AzureMetrics.xlsx            # 6 tabs: VM/SQL/AppPlan sizing, diagnostics
├── 04_Governance/
│   ├── AzureGovernance.html         # Interactive governance report (AzGovViz-style)
│   └── AzureGovernance.xlsx         # MG hierarchy, policies, RBAC, Defender
├── 05_Security/
│   └── AzureSecurity.xlsx           # CSPM, MCSB, plans, incidents, alerts, Endpoint, source status
├── 06_Checklists/
│   └── AzureChecklists.xlsx         # Non-compliant findings from Azure/review-checklists ARG checks
└── 07_Dashboard/
    └── WAF_Dashboard.html           # ★ Final consolidated dashboard
```

## Dashboard Features

### Final console summary and collection gaps

The launcher prints a per-phase status (`Completed`, `Partial`, `Failed`, `Skipped`, or `NotRun`) and saves the same evidence to `AzureWorkshop/AssessmentSummary.json`. Review:

- **Errors:** terminating/non-terminating PowerShell errors and dashboard generation failures.
- **Warnings / incomplete data:** collection warnings, permission failures, unavailable/partial security sources (including the required access), unreadable workbooks, and failed checklist queries.
- **No data returned:** empty worksheets, placeholder rows, and resources with no metric samples. Empty results alone are **not** treated as errors or evidence of a healthy environment.
- **Skipped by request:** explicitly skipped phases and security sources.

Each entry identifies the phase and dataset/resource when available. Failed metric calls now include their resource ID and the underlying error. Checklist query failures are also preserved in the workbook's `QueryErrors` sheet, instead of silently appearing as zero findings.

A failed collection phase does not prevent the remaining phases from running. Missing, stale, or unreadable phase workbooks are retried up to three times; Advisor and FinOps are validated separately even though they share a folder. Recovered attempts remain visible in the summary. The launcher exits with code **1** if a phase or dashboard generation failed; partial results and explicitly skipped phases do not by themselves produce a nonzero exit code. An unexpected orchestration error still prints/saves the summary and marks unreached phases as `NotRun`. This summary covers the assessment phases after sign-in and scope selection; prerequisite/authentication failures stop before the assessment starts.

The sign-in change uses [`Update-AzConfig -LoginExperienceV2 Off -Scope Process`](https://learn.microsoft.com/powershell/azure/configure-global-settings): it does not change the saved user preference or remove the workshop's multi-subscription picker.

Offline PowerShell regression tests (no Azure sign-in or queries):

```powershell
pwsh -NoProfile -File ./tests/Test-WorkshopReporting.ps1
```

The Python agent produces a **WAF_Dashboard.html** with:

- **Overall WAF Score** (0-100, weighted across 5 pillars)
- **Per-Pillar Scores** with visual progress bars
- **Prioritized Action Items** sorted by severity (Critical → Low)
- **Resource Summary** tables
- **Advisor Findings** aggregated view
- **Dedicated Security tab** for CSPM recommendations, MCSB compliance, Defender plans, XDR incidents/alerts, Endpoint exposure, and source coverage
- **Evidence-based remediation cards** generated from the highest-priority observed action items, balanced across WAF pillars. Each card preserves its evidence source and affected scope, and links to a service-specific Microsoft Learn guide only when the finding directly supports that implementation path; otherwise it requests a pillar-level architecture review.
- **Dashboard-wide subscription filter** (bar under the tabs): hides table rows (every table with a Subscription column), action items, remediation cards, and the Overview charts for unselected subscriptions, shows how many of each action's affected resources fall inside the selection, and **recomputes every pillar score and the overall score** (pillar cards, score breakdowns, and the pillar chart) for the selected subscriptions. Pillar scores are computed from per-subscription counts (assessed-resource pool from the Governance `ResourceSummary`, Defender Secure Score per subscription), so selecting every subscription reproduces the unfiltered scores exactly. A pillar with no data for the selection (for example Security when none of the selected subscriptions has a Secure Score) shows N/A and is left out of the overall average. Subscriptions without a Defender Secure Score are left out of the Security average (an estimate from findings isn't comparable to the Secure Score), and a note under the Security score names them. Subscriptions are matched by name or GUID, and items whose subscription can't be determined always stay visible.
- **Exposure-aware DDoS severity**: the Discovery phase also writes a `VNetPublicExposure` sheet mapping public IPs to the VNets that host them (through network interfaces, Application Gateway, Firewall, Bastion, gateways, and public load balancers, including VMSS/AKS backends). VNets without DDoS Protection that host public IPs are rated **High**; those with none are rated **Low**. Workbooks created before this sheet existed keep the previous **Medium** rating until Discovery is re-run.

### Scoring Logic

| Pillar | What's Evaluated |
|---|---|
| **Reliability** | Availability zones, backup vaults, DDoS, Advisor HA recs |
| **Security** | Defender Secure Score, CSPM recommendations, MCSB, Defender plans, XDR incidents/alerts, public storage, Key Vault, and TLS |
| **Cost Optimization** | Orphaned resources, deallocated VMs, right-sizing, Advisor |
| **Operational Excellence** | Diagnostic settings, tag coverage, policy compliance |
| **Performance Efficiency** | Saturated VMs/SQL, Advisor performance recs |

## Parameters

### Launch-AzureWorkshop.ps1

| Parameter | Description |
|---|---|
| `-OutputDir` | Custom output directory. Default: `AzureWorkshop` at the repository root |
| `-SkipMetrics` | Skip the metrics phase (faster, but no right-sizing data) |
| `-SkipFinOps` | Skip the extended cost export (actual cost, budgets, reservation utilization) |
| `-KeepPrevious` | Archive the previous output folder (timestamp suffix) instead of deleting it |
| `-SkipGraphSecurity` | Skip Microsoft Graph sign-in and incidents/alerts/app credentials/guest-user checks and collection, keeping Defender for Cloud + Endpoint data |
| `-ForceAccountSelection` | Force a full interactive sign-in page if the account picker seems stuck on a cached account |
| `-SubscriptionIds` | Comma-separated subscription IDs; bypass the workshop picker for scripted runs |
| `-NonInteractive` | Print prerequisite results without confirmation screens; required failures still stop the run. Use `-SubscriptionIds` to set scope explicitly. Azure/Graph authentication may still require interaction. |

### Individual Scripts

Each script can also be run standalone:
```powershell
./powershell/Invoke-AzureDiscovery-CloudShell.ps1      # Runs independently
./powershell/Invoke-AzureAdvisor-CloudShell.ps1        # Runs independently
./powershell/Invoke-AzureMetrics-CloudShell.ps1        # Runs independently (slower)
./powershell/Invoke-AzureGovernanceViz-CloudShell.ps1  # Runs independently
./powershell/Invoke-AzureSecurity-CloudShell.ps1       # Runs independently; requests optional Graph scopes
./powershell/Invoke-AzureSecurity-CloudShell.ps1 -LookbackDays 90
./powershell/Invoke-AzureSecurity-CloudShell.ps1 -SkipGraphSecurity     # Keep Cloud + Endpoint; skip Graph sign-in
./powershell/Invoke-AzureSecurity-CloudShell.ps1 -MaxEndpointRecords 10000
./powershell/Invoke-AzureSecurity-CloudShell.ps1 -SkipDefenderPortal  # Defender for Cloud posture only
./powershell/Invoke-AzureChecklists-CloudShell.ps1     # Runs independently; scans all community checklists
./powershell/Invoke-AzureChecklists-CloudShell.ps1 -Services keyvault,aks,storage  # Scope to specific services
```

### Security Data Sources

| Source | Data | Access behavior |
|---|---|---|
| Defender for Cloud via Azure Resource Graph | Secure Score, controls, recommendations, MCSB, regulatory standards, plans, cloud alerts | Uses existing Azure RBAC context |
| Microsoft Graph Security | Defender XDR incidents and alerts | Prompts for delegated consent when scopes are missing |
| Defender for Endpoint API | Machines, security recommendations, vulnerabilities | Requires a compatible license, API role, and token audience |

Check the `SourceStatus` worksheet before interpreting zero findings. `NoData` means the source was queried successfully and returned no records; `Forbidden`, `Unavailable`, `Partial`, or `Skipped` means the assessment does not have complete visibility for that source. Defender for Endpoint datasets default to 5,000 records per sheet; reaching `-MaxEndpointRecords` is reported as `Partial` so the workbook closes predictably.

### Checklist Data Source

`Invoke-AzureChecklists-CloudShell.ps1` runs each community check's embedded Azure Resource Graph query against the current subscription(s), using the checklist JSON files vendored locally under [`checklists/`](checklists/) — sourced from [Azure/review-checklists](https://github.com/Azure/review-checklists). This is **not an official Microsoft dataset**; it's an open-source, community-curated set of WAF checks per Azure service (Key Vault, AKS, Storage, etc.), each tagged with a Reliability/Security/Cost/Operations/Performance pillar.

- No GitHub/network access is required at run time — only Azure Resource Graph, same as every other script in this toolkit. This keeps it safe to run from a locked-down Cloud Shell/launcher session.
- Run `./powershell/Update-ReviewChecklists.ps1` manually (from a machine with internet access) whenever you want to refresh `checklists/` with the latest upstream files, then commit the folder.
- Findings only **add action items** to the dashboard (tagged with their source and a link back to the check's documentation) — they do **not** change the Advisor Score pillar math described below.
- Use `-Services` to scope the scan to specific checklist files (e.g. `-Services keyvault,aks,storage`) if a full catalog scan is too slow.

## Notes

- All queries are **read-only** — no changes are made to the environment.
- Results auto-paginate fully (1,000 rows per page via Azure Resource Graph, looping until every page is retrieved) and automatically retry with backoff on throttling (`429`/`5xx`) — tested for tenants with up to ~250 subscriptions.
- The metrics script is the slowest (~3-10 min per 100 resources) as it queries per-resource; it scales with resource count more than subscription count.
- Use `-SkipMetrics` if you're short on time during a workshop.
- The Governance HTML can be used standalone as an AzGovViz-lite alternative.
- Security API failures are isolated by source and do not prevent the workbook or dashboard from being generated.
- Checklist findings from Azure/review-checklists are additive action items only and never affect pillar scores.

## License

This project is licensed under the [MIT License](LICENSE).
