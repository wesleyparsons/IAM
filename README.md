# IAM

PowerShell scripts and queries for identity and access management reporting across
on-premises Active Directory and Entra ID.

| Folder | Script | Purpose |
|---|---|---|
| `ActiveDirectory` | [Get-ADGroupMembership.ps1](#get-adgroupmembershipps1) | Exports the members of a list of AD groups |
| `ActiveDirectory` | [Get-DuplicateNamedAccounts.ps1](#get-duplicatenamedaccountsps1) | Finds AD users sharing a base name (e.g. standard + admin accounts) |
| `Entra` | [Get-AccessPackageReviewReport.ps1](#get-accesspackagereviewreportps1) | Reports the latest access review decisions for access packages |
| `Entra` | [Get-EntraDuplicateNamedAccounts.ps1](#get-entraduplicatenamedaccountsps1) | Finds Entra users sharing a base display name |
| `Entra` | [Get-EntraGroupDeviceAssignments.ps1](#get-entragroupdeviceassignmentsps1) | Lists the devices in a group and who each is assigned to |
| `Entra` | [Get-PIMRoleAssignments.ps1](#get-pimroleassignmentsps1) | Audits PIM eligible, active and activated role assignments |
| `Entra` | [Get-PasskeyRegistrationDetails.ps1](#get-passkeyregistrationdetailsps1) | Reports passkey / WHfB registration for employees and admins |
| `Entra/kql` | [PIMActivationsAndApprovals.kql](#pimactivationsandapprovalskql) | Log Analytics query listing PIM activations and their approvers |

---

# ActiveDirectory

## Get-ADGroupMembership.ps1

Reads a CSV of AD groups and exports the members of each group to a CSV. Each member is
written as a row with `Group Name`, `Member Name` (display name), `Member UPN` and
`Enabled`.

### How group selection works

- `-InputCsv <path>` is required. The group identifier is read from the first column
  found named any of: `GroupName`, `Group`, `Name`, `SamAccountName`, `Identity`, `DN`,
  `DistinguishedName`. If none match, the first column in the file is used (with a
  warning).
- If the CSV has no header row, pass `-NoHeader` and the first column is treated as the
  group name.

### How output works

- Writes a local CSV: `-OutputCsv` (defaults to `.\GroupMembership_<timestamp>.csv`).
- Members that are groups, computers or contacts are still listed; `Member UPN` and
  `Enabled` are only populated for user objects. Pass `-Recursive` to expand nested
  groups down to their individual users instead.
- Groups are never silently dropped — problem groups get a placeholder row:
  `<GROUP NOT FOUND>`, `<COULD NOT ENUMERATE MEMBERS>` or `<NO MEMBERS>`.

### Authentication

Runs as the current Windows user. The account needs read access to the relevant groups
and user objects. Pass `-Server` to target a specific domain controller or domain.

### Required modules

- `ActiveDirectory` (RSAT). Not auto-installed — the script stops if it's missing.

### Examples

```powershell
.\Get-ADGroupMembership.ps1 -InputCsv .\groups.csv
```

Lists the immediate members of each group in `groups.csv`.

```powershell
.\Get-ADGroupMembership.ps1 `
    -InputCsv .\groups.csv `
    -OutputCsv .\members.csv `
    -Recursive
```

Expands nested groups so the output lists every underlying user.

### Parameters reference

| Parameter | Purpose | Default |
|---|---|---|
| `-InputCsv` | Path to the CSV listing the groups to process | — (required) |
| `-OutputCsv` | Path to write the results to | `.\GroupMembership_<timestamp>.csv` |
| `-Server` | Domain controller / domain to target | current domain |
| `-Recursive` | Expand nested groups to their underlying users | off |
| `-NoHeader` | Treat the input CSV as headerless | off |

## Get-DuplicateNamedAccounts.ps1

Groups AD users by base name (`First Last`) and lists every account that shares it — e.g.
`First Last`, `First Last - Admin`, `First Last Admin` — showing whether each is enabled.
Read-only.

### How name matching works

- **Base name** = the text before ` - ` if present, otherwise the first two words of the
  account name. En/em dashes and extra whitespace are normalised first.
- The **standard account** is the one whose name equals the base name exactly; the
  others are "trailed" accounts (admin, test, etc.).
- Only base names shared by more than one account are reported.
- Three-part names (e.g. `Mary Ann Smith`) are grouped on the first two words, so check
  those by eye.

### How output works

- Writes a local CSV: `-OutputPath` (defaults to `.\DuplicateNameAccounts_<timestamp>.csv`)
  with `Gap`, `BaseName`, `Name`, `SamAccountName`, `Enabled`, `IsStandard`,
  `StandardAccount` (`Enabled`/`Disabled`/`None`), `LastLogonDate` and `OU`.
- **`Gap`** is `True` when the standard account is disabled or missing but a trailed
  account is still enabled — typically a leaver whose admin account was missed. Gap rows
  are sorted to the top and also printed to the console.

### Authentication

Runs as the current Windows user, who needs read access to the user objects.

### Required modules

- `ActiveDirectory` (RSAT), enforced via `#Requires`.

### Examples

```powershell
.\Get-DuplicateNamedAccounts.ps1
```

Scans every user in the domain.

```powershell
.\Get-DuplicateNamedAccounts.ps1 `
    -SearchBase 'OU=Users,DC=contoso,DC=com' `
    -OutputPath .\duplicates.csv
```

Limits the scan to a single OU.

### Parameters reference

| Parameter | Purpose | Default |
|---|---|---|
| `-SearchBase` | OU distinguished name to limit the search to | whole domain |
| `-OutputPath` | Path to write the report to | `.\DuplicateNameAccounts_<timestamp>.csv` |

---

# Entra

## Get-AccessPackageReviewReport.ps1

Reports the outcome of the latest access review for a set of Entitlement Management
access packages. For each package it finds the matching access review definition(s),
pulls the most recent completed instance, and lists every decision: `User`, `Reviewer`,
`Outcome`, `Justification` — plus `ReviewYear` and `ReviewQuarter` (derived from the
review's end date) so the output can be filtered by calendar year/quarter downstream.

### How package selection works

Pick exactly one of these (mutually exclusive):

- **CSV** — `-InputCsv <path>` (local file) or `-InputCsvBlobName <name>` (downloaded
  from Blob Storage). The CSV needs one column named any of: `DisplayName`, `Name`,
  `AccessPackage`, `AccessPackageName`, or `Id`.
- **Prefix match** — `-AccessPackagePrefix <prefix1>,<prefix2>,...` selects every access
  package whose display name starts with any of the given prefixes, no CSV needed.

### How output works

- Always writes a local CSV: `-OutputCsv` (defaults to `.\AccessPackageReviewReport.csv`).
- Optionally also uploads that CSV to Blob Storage with `-UploadToBlob` (for Power BI to
  consume via its Blob Storage connector). Each run uploads under a new timestamped blob
  name by default, so Power BI's "combine files" feature accumulates history across runs
  rather than overwriting a single snapshot.

### Authentication

- Interactively (default): prompts an interactive `Connect-MgGraph` sign-in. If using
  Blob Storage input/output, also prompts an interactive `Connect-AzAccount` sign-in.
- In Azure Automation: pass `-UseManagedIdentity` to use the Automation account's
  system-assigned managed identity for both Graph and Storage auth (no prompts). Pass
  `-ManagedIdentityClientId <id>` instead if using a user-assigned identity.
  - The identity's service principal needs the Graph application permissions
    `EntitlementManagement.Read.All` and `AccessReview.Read.All` (admin-consented).
  - If using Blob Storage input/output, the identity also needs the **Storage Blob Data
    Contributor** role on the storage account/container (no storage account key used).

### Required modules

- Always: `Microsoft.Graph.Authentication`, `Microsoft.Graph.EntitlementManagement`,
  `Microsoft.Graph.Identity.Governance`
- Only if using Blob Storage input/output (`-UploadToBlob` or `-InputCsvBlobName`):
  `Az.Accounts`, `Az.Storage`

Modules are auto-installed (`Install-Module -Scope CurrentUser`) if missing.

### Examples

#### 1. Interactive, CSV in / CSV out

```powershell
.\Get-AccessPackageReviewReport.ps1 `
    -InputCsv .\packages.csv `
    -OutputCsv .\AccessPackageReviewReport.csv
```

Prompts an interactive Graph sign-in, reads the package list from `packages.csv`, and
writes the report to `AccessPackageReviewReport.csv`.

#### 2. Interactive, prefix match / CSV out

```powershell
.\Get-AccessPackageReviewReport.ps1 `
    -AccessPackagePrefix 'PROD-', 'FIN-' `
    -OutputCsv .\AccessPackageReviewReport.csv
```

No CSV needed — selects every access package whose display name starts with `PROD-` or
`FIN-`.

#### 3. Azure Automation, CSV in / CSV+Blob out

```powershell
.\Get-AccessPackageReviewReport.ps1 `
    -UseManagedIdentity `
    -InputCsv .\packages.csv `
    -UploadToBlob `
    -StorageAccountName myiamstorage
```

Use this when the package list is small and stable enough to ship as a file alongside
the runbook (e.g. baked into the runbook's working directory). Authenticates via managed
identity, writes the local CSV, then uploads it to the `access-review-reports` container
(default `-StorageContainerName`) for Power BI to pick up.

#### 4. Azure Automation, Blob in / Blob out (fully unattended)

```powershell
.\Get-AccessPackageReviewReport.ps1 `
    -UseManagedIdentity `
    -InputCsvBlobName packages.csv `
    -UploadToBlob `
    -StorageAccountName myiamstorage
```

The package list itself is edited by uploading a new blob to the
`access-review-input` container (default `-InputCsvContainerName`) — no runbook
redeploy needed to change the list. Same storage account and managed identity handle
both the input download and the output upload; the identity needs **Storage Blob Data
Contributor** on it.

#### 5. Azure Automation, prefix match / Blob out

```powershell
.\Get-AccessPackageReviewReport.ps1 `
    -UseManagedIdentity `
    -AccessPackagePrefix 'PROD-', 'FIN-' `
    -UploadToBlob `
    -StorageAccountName myiamstorage
```

No CSV at all — packages are selected by prefix, report is uploaded to Blob Storage for
Power BI.

### Parameters reference

| Parameter | Purpose | Default |
|---|---|---|
| `-InputCsv` | Local path to the package list CSV | — |
| `-InputCsvBlobName` | Blob name to download the package list from | — |
| `-InputCsvContainerName` | Container to download the input CSV from | `access-review-input` |
| `-AccessPackagePrefix` | Display-name prefix(es) to select packages by | — |
| `-OutputCsv` | Local path to write the report to | `.\AccessPackageReviewReport.csv` |
| `-UseManagedIdentity` | Use managed identity instead of interactive sign-in | off |
| `-ManagedIdentityClientId` | Client ID of a user-assigned managed identity | system-assigned |
| `-UploadToBlob` | Also upload the report CSV to Blob Storage | off |
| `-StorageAccountName` | Storage account for blob input/output | — (required if either blob feature is used) |
| `-StorageContainerName` | Container to upload the report to | `access-review-reports` |
| `-BlobName` | Blob name for the uploaded report | `AccessPackageReviewReport_<timestamp>.csv` |

### Power BI

Point Power BI's **Blob Storage** connector at the `access-review-reports` container and
use "combine files" — each run's CSV lands as a separate timestamped blob, so combining
them builds up history that can be sliced by `ReviewYear`/`ReviewQuarter` in Power BI.

## Get-EntraDuplicateNamedAccounts.ps1

Entra ID version of [Get-DuplicateNamedAccounts.ps1](#get-duplicatenamedaccountsps1).
Groups users by base display name (`First Last`) and lists every account sharing it,
showing whether each is enabled and whether it's synced from AD or cloud-only.
Read-only.

### How name matching works

- Same rules as the AD script: base name = text before ` - ` if present, otherwise the
  first two words of `displayName`. Matching is case-insensitive.
- Users with no display name are skipped.
- Guests are excluded unless `-IncludeGuests` is passed.

### How output works

- Writes a local CSV: `-OutputPath` (defaults to
  `.\EntraDuplicateNameAccounts_<timestamp>.csv`) with `Gap`, `BaseName`, `DisplayName`,
  `UserPrincipalName`, `Enabled`, `Source` (`Synced`/`CloudOnly`), `IsStandard`,
  `StandardAccount`, `LastSignIn`, `Created` and `Id`.
- **`Gap`** has the same meaning as in the AD script (standard account disabled/missing,
  trailed account still enabled). The console summary also counts enabled cloud-only
  trailed accounts in gap groups — these won't be cleaned up by AD offboarding.
- `LastSignIn` is only populated with `-IncludeSignIn`.

### Authentication

Interactive `Connect-MgGraph` sign-in with delegated scopes:

- `User.Read.All`
- `AuditLog.Read.All` — only with `-IncludeSignIn` (also needs Entra ID P1/P2)

### Required modules

- `Microsoft.Graph.Authentication`, `Microsoft.Graph.Users` (enforced via `#Requires`)

### Examples

```powershell
.\Get-EntraDuplicateNamedAccounts.ps1
```

Member accounts only, no sign-in data.

```powershell
.\Get-EntraDuplicateNamedAccounts.ps1 -IncludeSignIn -IncludeGuests
```

Includes guest accounts and each account's last sign-in date.

### Parameters reference

| Parameter | Purpose | Default |
|---|---|---|
| `-IncludeSignIn` | Add each account's last sign-in date | off |
| `-IncludeGuests` | Include guest accounts | off (members only) |
| `-OutputPath` | Path to write the report to | `.\EntraDuplicateNameAccounts_<timestamp>.csv` |

## Get-EntraGroupDeviceAssignments.ps1

Lists the devices in an Entra ID group and who each device is assigned to. For every
device it returns the Entra device details (name, OS, join type, enabled, last sign-in),
the Entra registered owner(s) and user(s), and — if the device is Intune-managed — the
Intune primary user, compliance state, last sync and serial number.

### How group selection works

Pick exactly one of these (mutually exclusive):

- `-GroupName <name>` — looked up by display name. If more than one group has that
  name, the matches are listed and the script stops; re-run with `-GroupId`.
- `-GroupId <id>` — the group's object ID.

Pass `-IncludeNested` to include devices from nested groups (transitive membership).

### How output works

- Prints a summary table to the console and returns the full objects to the pipeline,
  so the results can be piped or assigned to a variable.
- Optionally writes a CSV with `-CsvPath`.

### Authentication

Interactive `Connect-MgGraph` sign-in (skipped if already connected) with delegated
scopes:

- `GroupMember.Read.All`
- `Device.Read.All`
- `User.ReadBasic.All`
- `DeviceManagementManagedDevices.Read.All`

### Required modules

- `Microsoft.Graph.Authentication`, `Microsoft.Graph.Groups`,
  `Microsoft.Graph.Identity.DirectoryManagement`, `Microsoft.Graph.DeviceManagement`

Not auto-installed — install with `Install-Module Microsoft.Graph -Scope CurrentUser`.

### Examples

```powershell
.\Get-EntraGroupDeviceAssignments.ps1 -GroupName "SG-Intune-Kiosk-Devices"
```

Console output only.

```powershell
.\Get-EntraGroupDeviceAssignments.ps1 `
    -GroupId 00000000-0000-0000-0000-000000000000 `
    -IncludeNested `
    -CsvPath .\devices.csv
```

Looks the group up by ID, includes nested group members, and exports to CSV.

### Parameters reference

| Parameter | Purpose | Default |
|---|---|---|
| `-GroupName` | Display name of the group | — |
| `-GroupId` | Object ID of the group | — |
| `-IncludeNested` | Include devices from nested groups | off |
| `-CsvPath` | Path to export the results to | — (no CSV) |

## Get-PIMRoleAssignments.ps1

Audits Entra PIM directory role assignments, highlighting permanently active
assignments that should be reviewed. Assignments are reported in three categories:

- **Eligible** — the principal can activate the role through PIM
- **Active** — the role is directly assigned (permanent or time-bound). Active
  assignments with no end date are flagged `PERMANENT`.
- **Activated** — the principal currently holds the role because they activated an
  eligible assignment

Principals are resolved to users, service principals (`[SP]`) or groups (`[Group]`).

### How filtering works

- `-ExcludeServicePrincipals` — drops all service principals from the report.
- `-ExcludeMicrosoftFirstParty` — drops only Microsoft-published service principals
  (identified by their app owner tenant ID).

Excluded assignments are counted in the console summary.

### How output works

- Prints a summary (counts per category) followed by tables for permanent, eligible,
  time-bound active and currently activated assignments.
- Always writes a CSV to `.\PIM_Audit_<timestamp>.csv` in the current directory.

### Authentication

Interactive `Connect-MgGraph` sign-in with delegated scopes:

- `RoleManagement.Read.Directory` (or `RoleManagement.Read.All`)
- `Directory.Read.All`

### Required modules

- PowerShell 7+
- `Microsoft.Graph.Identity.Governance`, `Microsoft.Graph.Users`,
  `Microsoft.Graph.Applications`, `Microsoft.Graph.Groups` (enforced via `#Requires`)

### Examples

```powershell
.\Get-PIMRoleAssignments.ps1
```

Every assignment, including service principals.

```powershell
.\Get-PIMRoleAssignments.ps1 -ExcludeMicrosoftFirstParty
```

Hides Microsoft first-party apps so the report focuses on your own users, groups and
apps.

### Parameters reference

| Parameter | Purpose | Default |
|---|---|---|
| `-ExcludeServicePrincipals` | Exclude all service principals | off |
| `-ExcludeMicrosoftFirstParty` | Exclude Microsoft first-party service principals | off |

## Get-PasskeyRegistrationDetails.ps1

Reports passkey / Windows Hello for Business registration for interactive (employee)
accounts in Entra ID, with optional separate reporting for admin accounts. Each user is
categorised by the phishing-resistant methods they have registered:

- Windows Hello for Business
- Microsoft Authenticator passkey
- Windows Hello passkey (non-WHfB)
- Other device-bound passkey (typically FIDO2 security keys)
- Synced passkey

### How user selection works

- **Standard users** — enabled accounts matched by `-ScopeBy`:
  - `EmployeeType` (default) — `employeeType` equals `-EmployeeTypeValue`
    (default `Permanent`)
  - `EmployeeId` — `employeeId` is populated
- **Admin accounts** — accounts whose UPN starts with any `-AdminUpnPrefix`
  (default `a-`, `ca-`) are always excluded from the standard population. Pass
  `-IncludeAdminAccounts` to report on them separately (enabled accounts only, no
  employee filter applied).

### How output works

All files are written to `-OutputFolder` (defaults to the current directory, created if
missing), with a `<timestamp>` suffix. Per population (`Passkey-Users-*` and, with
`-IncludeAdminAccounts`, `Passkey-Admins-*`):

- `-Registration-` — one row per user with a column per method, `AnyFido2Passkey`,
  `AnyPhishResistant`, `HoldsAdminRole` and the raw `MethodsRegistered`
- `-Summary-` — count and percentage per category, plus users missing from the
  registration report
- `-Dept-PhishResistant-` / `-Dept-Authenticator-` — registration rates by department

With `-IncludeFido2Detail`, also writes `-KeyDetail-` files listing each FIDO2 passkey's
name, model and AAGUID.

### Authentication

Interactive `Connect-MgGraph` sign-in with delegated scopes:

- `User.Read.All`
- `AuditLog.Read.All`
- `UserAuthenticationMethod.Read.All` — only with `-IncludeFido2Detail`

The registration report requires Entra ID P1/P2.

### Required modules

- `Microsoft.Graph.Authentication`

### Examples

```powershell
.\Get-PasskeyRegistrationDetails.ps1
```

Standard users with `employeeType = 'Permanent'`, files written to the current
directory.

```powershell
.\Get-PasskeyRegistrationDetails.ps1 `
    -ScopeBy EmployeeId `
    -IncludeAdminAccounts `
    -IncludeFido2Detail `
    -OutputFolder 'C:\Reports\Passkeys'
```

Selects standard users by `employeeId`, reports admin accounts separately, and adds
per-key FIDO2 detail.

### Parameters reference

| Parameter | Purpose | Default |
|---|---|---|
| `-ScopeBy` | How to select standard users: `EmployeeType` or `EmployeeId` | `EmployeeType` |
| `-EmployeeTypeValue` | `employeeType` value to match when `-ScopeBy EmployeeType` | `Permanent` |
| `-IncludeAdminAccounts` | Also report on admin-prefixed accounts separately | off |
| `-AdminUpnPrefix` | UPN prefix(es) identifying admin accounts | `a-`, `ca-` |
| `-IncludeFido2Detail` | Pull model + AAGUID for each FIDO2 passkey | off |
| `-OutputFolder` | Folder to write the reports to | `.` |

## PIMActivationsAndApprovals.kql

KQL query for the Entra `AuditLogs` table (Log Analytics / Sentinel) listing every PIM
role activation along with who approved it. The "completed" and "approved" audit events
for each activation are joined on `CorrelationId` into a single row with `Time`,
`Activator`, `ActivatorUPN`, `RoleName`, `Justification`, `TicketNumber`, `Approver`,
`ApproverUPN` and `ApprovalStatus` (`Approved` or `No Approval Required`). Missing
values show as `None`. Results are sorted newest first.

Requires Entra audit logs to be sent to a Log Analytics workspace via diagnostic
settings. Run it in the workspace's **Logs** blade and set the time range there.
