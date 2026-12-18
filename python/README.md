# Azure WAF/CAF Workshop - Python edition

Functional Python port of the PowerShell workshop (`Launch-AzureWorkshop.ps1` and the
`Invoke-Azure*-CloudShell.ps1` scripts). Same phases, same output folder layout, same
Excel sheet names/columns, so the existing [generate-dashboard.py](../generate-dashboard.py)
consumes either version's output interchangeably.

Unlike the PowerShell version (which needs `pwsh` + Az modules), this port only depends
on cross-platform Python SDKs, so it runs the same way on **Windows, macOS, and Linux**.

## Setup

Nothing to install manually. Every script checks for its required packages on
startup and installs anything missing into whichever Python interpreter runs it
(same self-installing behavior as the PowerShell scripts' `Install-Module`) - just
make sure Python 3.9+ is on your machine, then run a script:

```bash
python launch_workshop.py
```

The first run prints `Installing missing Python dependencies (...)` and installs them
automatically; every run after that starts immediately since the packages are already
present. No venv is required - this works the same whether you use the system Python,
a venv, or any other interpreter, on any OS.

If you prefer an isolated environment (optional, not required):

```bash
# Windows (PowerShell)
python -m venv .venv
.venv\Scripts\Activate.ps1
python launch_workshop.py

# macOS / Linux
python3 -m venv .venv
source .venv/bin/activate
python launch_workshop.py
```

Requires access to the Azure subscriptions being assessed (Reader role is enough for
most data; Cost Management Reader / Billing Reader / Key Vault Get / Microsoft Graph
Security roles unlock the optional cost and security datasets, same as the PowerShell
version).

> On Windows, always invoke scripts as `python launch_workshop.py` (never
> `.\launch_workshop.py` directly) - `.py` files aren't reliably associated with an
> interpreter in every Windows setup, and running the bare path can silently do nothing.

## Run the full workshop

```bash
python launch_workshop.py
```

This signs in once (interactive browser), auto-discovers every enabled subscription in
the tenant (no subscription picker), and runs all 7 phases into `../AzureWorkshop/`:

```
python launch_workshop.py --output-dir /path/to/ContosoAssessment
python launch_workshop.py --skip-metrics --skip-finops
python launch_workshop.py --keep-previous
python launch_workshop.py --skip-graph-security
```

## Run a single phase

Each phase script can also run standalone (it signs in and discovers subscriptions on
its own, writing to the current directory or `$AZWORKSHOP_OUTPUT` if set):

```powershell
python phase1_discovery.py
python phase2_advisor.py
python phase2b_finops.py
python phase3_metrics.py
python phase4_governance.py
python phase5_security.py
python phase6_checklists.py
```

## Design notes

- **Auth**: `azure-identity` `InteractiveBrowserCredential` (equivalent to
  `Connect-AzAccount`). The launcher passes the chosen subscription IDs and one
  assessment-scoped credential to every phase. Enabled-subscription metadata is
  enumerated once and reused for friendly names. Standalone scripts still honor
  `AZWORKSHOP_SUBSCRIPTION_IDS`, or discover all enabled subscriptions.
- **Resource Graph**: `azure-mgmt-resourcegraph` with the same KQL queries as the
  PowerShell scripts, paginated and retried with exponential backoff on 429/5xx.
- **Metrics**: classic `azure-mgmt-monitor` `metrics.list` per resource (the direct
  equivalent of `Get-AzMetric`). Pinned to `azure-mgmt-monitor==6.0.2` because 7.0.0
  removed the `diagnostic_settings` operation group this phase also depends on.
- **Cost Management / Microsoft Graph Security / Defender for Endpoint**: no official
  lightweight synchronous SDK covers these; accessed via direct REST calls using an
  `azure-identity` token, mirroring the PowerShell scripts' `Invoke-RestMethod` calls.
- **Dashboard**: [generate-dashboard.py](../generate-dashboard.py) is reused unchanged
  - it only reads raw Excel cell values, so it doesn't care which implementation
  produced the workbook.

## Collection performance and safety

`collection_io.py` uses only the standard library alongside the existing Azure SDKs:

- Independent inventory, Advisor, governance, FinOps and security Resource Graph
  queries run concurrently. Sheets and rows are written in the original order, only
  on the main thread; workbook objects are never shared with workers.
- Per-resource metrics, diagnostics, Key Vaults, subscription cost/budget/reservation
  requests, billing accounts, and independent security endpoints use bounded I/O
  concurrency. Resource Graph and Monitor clients/transports are worker-local.
  Credential token access is serialized; azure-identity still owns token refresh,
  permissions, scopes and interactive authentication.
- Identical queries within a phase are single-flight, keyed by exact query text,
  subscription scope, page size and retry settings. Each caller receives its own
  mutable rows. Results/errors do not survive a phase retry. Dependency probes run
  once per interpreter process, not once per phase import.
- Resource Graph skip-token pages and REST continuation links remain sequential
  within each request chain, with existing retry/backoff behavior. ARM reservation,
  budget, billing account and Cost Management continuation pages are also collected.
  Rows received before a subscription's later-page failure are retained, with the
  existing warning. Defender for Endpoint retains its existing configurable record
  cap and accurately reports `Partial` at a page boundary.
- Checklist queries remain deduplicated and batched (eight unique checks per call),
  with bisection down to individual queries on errors. Strict unions avoid silently
  dropping unsupported branches; failures print the query and error. Invalid batch
  markers trigger individual queries instead of silently discarding rows.

The default is **4 workers per independent I/O group**. Set
`AZWORKSHOP_WORKERS=1` for serial troubleshooting, or an integer up to 16 for a
larger group (checklists retain their additional maximum of 8):

```powershell
$env:AZWORKSHOP_WORKERS = "4"
python launch_workshop.py
```

When `AZWORKSHOP_WORKERS` is unset, Python also honors the shared
`AZWORKSHOP_COLLECTION_THROTTLE` setting (1–16, default 4), including for metrics.
The Python-specific setting takes precedence when both are present.
Both settings accept only integers from 1 through 16: empty, non-numeric and
out-of-range values raise an explicit configuration error, never a silent fallback
or clamp. An overridden shared setting is not used or validated.

Two independent groups can overlap (for example Advisor queries and reservation
requests), so this is not a tenant-wide request-rate limit. Phases themselves stay
sequential: this preserves `AZWORKSHOP_OUTPUT`, validation/retry behavior, dashboard
ordering, and interactive authentication without process-global environment races.
Pricing remains on the workbook thread and reuses the existing SKU/region cache.

Offline regression tests compare all seven collectors at one and four workers,
including complete workbook cell values, query/scope coverage and API calls:

```powershell
python -m unittest discover -s tests -p "test_collection_*.py" -v
```

These tests also cover multi-page results, retry exhaustion, permission failures,
source error visibility, SQL CPU fallback, single-flight call counts and bounded
concurrency. The synthetic I/O benchmark prints serial/parallel elapsed times;
actual tenant speedups depend on latency, workload, permissions and throttling.
