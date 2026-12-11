# SQL Server inventory

[sql_esu_status.py](sql/sql_esu_status.py) inventories SQL Server on Azure VMs and
Azure Arc. It reads Azure resource metadata and extension instance views; it
does not register, upgrade, repair, or change resources.

> **Disclaimer:** This is an independently maintained project, not a Microsoft
> service or product. It is provided "as is," without warranties or an obligation
> to provide support.
>
> **Inventory and estimates only:** Results may be incomplete or inaccurate.
> They are not a licensing, entitlement, billing, security, or patch-compliance
> certification. Validate findings against current Microsoft documentation,
> your agreements, and your own environment before making operational or
> commercial decisions.

## Prerequisites and installation

- Python 3.10 or newer.
- Azure CLI or Azure PowerShell with Az.Accounts, signed in before running.
- Read access to the relevant Resource Graph inventory, Compute VM/extension
  instance views, regional SKU/extension catalogs, and provider registration
  metadata. Reader on the selected subscriptions is a typical starting point;
  results depend on the actual permissions and scope. Optional EA department
  mapping also requires access to the EA billing hierarchy.
- Network access to Azure management APIs and the public Azure Retail Prices API.

From the repository root, create a virtual environment and install dependencies.
These examples use PowerShell on Windows; adapt activation and paths for other
shells:

```powershell
python -m venv ".venv"
& ".\.venv\Scripts\Activate.ps1"
python -m pip install -r ".\requirements.txt"
python -m sql.sql_esu_status --help
```

In the standalone `az-sql-toolbox` copy, run from its root, not from its `sql`
subfolder. Keep the included `core` package alongside `sql`.

## Usage

The default includes both Azure VMs and Arc SQL instances, across all accessible
subscriptions in the selected tenant:

```powershell
python -m sql.sql_esu_status --output ".\exports\sql_esu_status.xlsx"
```

Select one deployment type and a pricing currency when needed:

```powershell
python -m sql.sql_esu_status `
    --only-sql-server-on-azure-virtual-machines `
    --pricing-currency EUR `
    --output ".\exports\sql_esu_status.xlsx"
```

Run `python -m sql.sql_esu_status --help` for all options.
Use `--only-sql-server-enabled-by-azure-arc` for an Arc-only workbook.
Use `--subscriptions "<subscription-id>,<another-subscription-id>"` to limit
inventory scope. The Arc ESU license lookup remains tenant-wide across accessible
license resources, including when inventory is subscription-filtered, so it can
find applicable tenant-scoped licenses. The tool does not change role assignments
or register providers to obtain access.

The default output is `sql_esu_status.xlsx`. Parent directories are created, and
an existing workbook at the output path is overwritten without prompting.

## Data handling

Reports and logs can contain tenant/subscription/resource identifiers, server and
resource-group names, instance metadata, optional business-entity names, and
diagnostic error text. Treat them as potentially sensitive customer data; review
and redact before sharing. Hidden calculation sheets are not anonymization.
Do not commit real exports, logs, credentials, or customer examples.

The inventory uses Azure management metadata, not direct SQL database queries or
guest commands. It contacts Azure APIs and the public pricing service; it does not
upload the workbook as part of report generation. Ignore rules help prevent
accidental commits but do not protect or untrack already committed files.

## Authentication

Authentication uses `--credential-source azure-cli` (default) or
`--credential-source azure-powershell`, with an existing `az login` or
`Connect-AzAccount` sign-in respectively. PowerShell needs a saved Az context
visible to a new process, not just an in-memory context in another shell.
Use `--tenant-id "<tenant-uuid>"` to select a tenant. Otherwise the selected
source's current default tenant is resolved once, logged and pinned for the run.
Missing contexts and unavailable sign-ins fail explicitly. The script does not
sign in, change contexts, choose another tenant or fall back between sources.
Source and tenant selection do not select a particular account within a tenant.

## Inventory and eligibility

All detected SQL releases are included, including instances with unknown
versions or uncertain eligibility. Use workbook filters to focus on a release.
Inventory combines SQL VM registrations and
SQL IaaS extensions, identified by publisher/type, with one row per Compute VM
resource ID. The registration status explicitly identifies extension-only VMs
and registrations without an extension. Missing resources are assessed within
the successfully queried scope; extension read errors remain unknown.

The **SQL Server on Azure VMs** sheet has these columns:

1. VM name (links to the Azure resource)
2. Subscription
3. Resource group
4. Region
5. SQL registration status
6. Installed SQL IaaS extension
7. System-assigned identity (Yes / No / Unknown)
8. ArcData registration (Registered / NotRegistered / Unregistered / Registering / Unknown)
9. SQL Management Service (Enabled / Disabled / Unknown)
10. Discovered SQL Engine instances
11. Detected SQL versions and editions
12. Inventory reliability
13. ESU candidate (2016)
14. ESU configured
15. Required action
16. Latest extension in region
17. Automatic extension upgrades
18. Diagnostics JSON

**Discovered SQL Engine instances** counts only ARG instance objects linked to
the VM whose service type is Engine. It excludes SSAS/SSRS/SSIS and does not fall
back to extension metadata. Zero means no Engine objects were discovered within
the successfully queried scope, not that SQL Server is absent. A positive count
does not establish inventory completeness, freshness, connectivity or ESU coverage.
The detailed instance sheet and diagnostics provide supporting evidence;
`sqlInstanceCount` retains its broader inventory/fallback meaning.

The optional business-entity selection adds **Business entity** after
Subscription. The candidate column always assesses **SQL Server 2016**,
independently of other detected releases; SQL 2014 pricing is
retained. Known primary-instance version/edition can establish Yes or No for the
reported instance. No means no eligible SQL 2016 was found in the reported
evidence, not proof that every installed instance was inventoried. Discovery
limitations remain in Inventory reliability. Version/edition pairs use detected
instance or extension evidence, not historical image metadata. Missing
information needed for eligibility and conflicting evidence remain unknown;
pricing is withheld for conflicting configurations. The report
shows inventory upload age without an arbitrary age cutoff. If conflicting
instance inventory predates extension metadata, the newer extension evidence is
displayed, but the conflict still needs investigation. Neither discovery source
certifies that every installed instance has been found.

The effective installed extension version must be available to assess the ESU
minimum `2.0.227.1`; a requested handler version such as `2.0` is not sufficient
evidence. Latest versions are retrieved once per region and compared numerically.
Published availability does not guarantee automatic-rollout approval. The
automatic-upgrade summary compares the SQL object's and extension's ongoing
upgrade flags; the separate deployment-time `autoUpgradeMinorVersion` flag is
retained in diagnostics.

## Diagnostics and limitations

Unified-inventory prerequisites are checked separately from ESU candidacy and
configuration. Diagnostics JSON includes:

- System-assigned managed identity is checked conservatively for unified
  inventory. This check is not proof that system identity is universally
  necessary; configurations using only user-assigned identity may also discover
  instances.
  If the Compute VM could not be matched in Resource Graph, the result is unknown,
  not "missing identity".
- `Microsoft.AzureArcData` registration state, lookup timestamp, and errors.
  The read-only ARM check runs once per subscription with SQL hosts, in parallel
  using the `--workers` limit. Pending registration and failed reads are not
  treated as registered. Credential tokens are cached across concurrent reads.
- The SQL Management Service column reads the extension's Boolean
  `SqlManagement.IsEnabled` setting. Missing or invalid settings remain Unknown;
  invalid evidence is logged and included in diagnostics. The SQL VM's
  `sqlManagement` value is retained as raw evidence, not used as a fallback.
  Management-mode labels do not independently establish the extension setting.
  `Full` never overrides a false or unknown flag.
  The main-agent component status remains in diagnostics, alongside provisioning
  and errors. Enabled describes the extension setting, not independently verified
  Windows service health or an ESU billing requirement.
- Unified-inventory minimum extension version `2.0.226.0` and
  `InventoryUploadOnAzureVM`. An absent override uses the documented enabled
  default on supported extension versions; invalid flag evidence remains unknown.
  This is an extension-scoped setting, not a subscription-level feature
  registration. It is read from the existing extension response, without an
  additional request or readable column.
- Region support is not assessed for ESU or unified inventory. No region is
  implicitly declared supported. Regional extension-version catalog retrieval
  remains enabled.

Missing, pending, or unknown prerequisites appear in **Required action**; identity,
provider and manageability counts also appear in the Summary sheet and final
logs. Identity, provider registration and SQL Management Service have separate
readable columns; other supporting fields remain in diagnostics.
Identity reuses the Resource Graph query; SQL manageability and other extension
flags reuse the instance-view read, extension-version catalogs are collected
once per region, SKU capabilities use one server-filtered catalog request per
distinct region rather than downloading the global catalog, and retail prices
are fetched once per report.
Within each catalog phase, regions are queried concurrently using the existing
`--workers` limit. Each worker returns its regional results before they are merged.
Both catalog phases show a progress bar with percentage, completed/total regions,
and elapsed time. Progress advances as each regional request finishes, without
waiting for earlier requests to complete.
Network connectivity is **Not tested**: the inventory does not run guest commands
or change firewall, identity, registration, extension, or ESU settings. Having an
instance resource, passing the manageability check, or meeting unified-inventory
prerequisites does not independently prove ESU billing or patch compliance.

**ESU configured is not proof of entitlement, billing, or installed patches.**
For Azure VMs, the extension-reported ESU flag is retained only in diagnostics;
it is not treated as independently confirmed enrollment. Missing plugin output
alone does not generate an enrollment warning. Provisioning failures and explicit
flag disagreements appear in Required action.

The Arc sheets retain the extension configuration (`esuConfigured`), raw
plugin flag (`esuRuntimeSubscribed`), explicitly extension-reported status
(`esuRuntimeStatus`), and applicable active license metadata as separate evidence.
Missing flag evidence remains blank, not false. Neither extension flags nor an
applicable active license independently establish coverage. The Summary
interpretation warning is included for Arc-only reports as well as Azure VM
and combined reports.

Diagnostics JSON contains selected IDs, raw states/flags, evidence timestamps,
registered-image metadata and errors, but not complete extension settings or
deployment tokens. Unavailable values use JSON `null`. Network connectivity and
patch compliance are not tested. Extension metadata timestamps are normalized to
UTC; the .NET `DateTime.MinValue` sentinel means unknown, not an invalid date.
The report fails explicitly rather than silently truncating diagnostics exceeding
Excel's 32,767-character cell limit.

## Progress and workbook

INFO logs identify the start and completion time of VM SKU capability collection,
regional extension catalogs, ArcData registration checks, Arc license/extension
reads, optional business-entity enrichment, pricing, calculations, and workbook
building/saving. Parallel catalog reads use progress bars rather than per-region
INFO messages, consistent with extension reads. Phase-level start/completion logs
and failure warnings remain visible.

Extension reads use a progress bar with percentage, completed/total hosts and
elapsed time instead of per-VM INFO messages. A final summary reports processed
and included hosts, registration gaps, provisioning failures, SQL 2016 candidate
counts and ESU configuration counts. Interactive terminals show live progress;
redirected output retains the final progress line and summary. Warnings and
errors remain visible through the same Rich console.

Azure-VM-only reports contain **Summary**, **SQL Server on Azure VMs**,
**Azure VM SQL Instances**, **Pricing Parameters**, and **Cost Calculations**.
Combined reports also contain **Arc Servers** and **Arc SQL Instances**.
Azure-hosted instances are excluded from the Arc inventory.
Pricing assumptions and calculations remain in their respective sheets;
estimates are not billing or coverage evidence.

Per-version Summary rows count the detected hosts and instances for each
edition independently of ESU pricing. Developer, Express, other unpriced
configurations, and unknown versions remain visible even when another host
of the same release has an ESU estimate. IDs are deduplicated case-insensitively
within each row. A host running several editions or releases can appear in
several rows; do not sum row host counts to obtain a distinct overall total.
The existing **Distinct eligible hosts/instances** metrics remain restricted
to ESU-eligible configurations and are deduplicated across pricing lines.

ESU pricing still selects the highest eligible edition once per host/release.
On a mixed Standard/Enterprise host, each edition has its own inventory counts,
but the host's estimate appears only on the Enterprise pricing row. Blank costs
mean no separate estimate, not zero charges. When instance resources are absent,
host-reported instance counts are used only if they can be assigned to a single
configuration; otherwise the instance count remains blank rather than inventing
a per-edition split. Existing conflict handling uses the host's selected evidence
instead of counting conflicting instance records again.

Monthly estimates use 730 hours and the current public retail meters found for
the selected currency, together with the reported core counts and offer/license
treatment. They are not invoice predictions or negotiated prices. The workbook's
Pricing Parameters and Cost Calculations sheets retain assumptions and formulas;
open it in an Excel-compatible application that recalculates formulas. Writing
the file does not independently evaluate those formulas or verify actual charges.

References: [Azure VM ESU requirements](https://learn.microsoft.com/azure/azure-sql/virtual-machines/windows/extended-security-updates-sql-vm)
and [unified inventory](https://learn.microsoft.com/azure/azure-sql/virtual-machines/windows/unified-inventory-sql-vm).

## License

This project is licensed under the [Apache License 2.0](LICENSE).
Third-party components remain subject to their respective licenses.
