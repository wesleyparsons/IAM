#Requires -Version 7.4
#Requires -Modules Microsoft.Graph.Authentication

<#
.SYNOPSIS
    Finds Entra ID user accounts that have not been used within a given number of days.

.DESCRIPTION
    Checks every enabled user account by default, or only admin accounts (matched on UPN
    prefix) with -AdminOnly. Add -IncludeDisabled to check disabled accounts as well.
    Read-only: nothing in the tenant is changed.

    "Used" means a successful sign-in, interactive or non-interactive, taken from
    signInActivity.lastSuccessfulSignInDateTime. Failed attempts do not count as use.

    Status values:
      Dormant    Has signed in successfully, but not within -InactiveDays.
      NeverUsed  No successful sign-in recorded, and created before the -InactiveDays window.
      New        No successful sign-in recorded, but created within the window.
      Active     Signed in successfully within the window.

    Dormant and NeverUsed accounts are returned. Use -IncludeActive to return all four.

    An existing Connect-MgGraph session is reused if it has the required permissions, so for
    unattended use, connect with a certificate first. Otherwise you are prompted to sign in.

    Requires Entra ID P1 or P2, and these Graph permissions:
      User.Read.All
      AuditLog.Read.All

    Entra only records sign-ins to Entra. An account synced from on-premises AD can be in
    daily use on-premises and still appear here. Check lastLogonTimestamp in AD before acting
    on any account where OnPremisesSynced is True.

.PARAMETER AdminOnly
    Check only accounts whose UPN starts with an admin prefix: a-, ca-, admin-, adm-

.PARAMETER AdditionalPrefix
    Extra prefixes to check alongside the defaults. Implies -AdminOnly.

.PARAMETER InactiveDays
    Days without a successful sign-in before an account counts as dormant. Default 90.
    Maximum 1095, because successful sign-in data only starts on 1 December 2023.

.PARAMETER IncludeActive
    Also return Active and New accounts.

.PARAMETER IncludeDisabled
    Also check disabled accounts. By default they are skipped, and the summary says how many.

.PARAMETER TenantId
    Tenant GUID to check. Guards against running in the wrong tenant on a reused session.

.EXAMPLE
    ./Get-EntraDormantAccount.ps1 | Format-Table

    Enabled accounts not used in the last 90 days.

.EXAMPLE
    ./Get-EntraDormantAccount.ps1 -AdminOnly -InactiveDays 30 | Format-Table

    Enabled admin accounts not used in the last 30 days.

.EXAMPLE
    ./Get-EntraDormantAccount.ps1 -AdditionalPrefix 'svc-', 't0-' -IncludeActive |
        Export-Csv ./admin-accounts.csv

    Every enabled admin account and its status, using the default prefixes plus svc- and t0-.

.EXAMPLE
    ./Get-EntraDormantAccount.ps1 -AdminOnly -IncludeDisabled | Where-Object { -not $_.Enabled }

    Dormant admin accounts that are already disabled, as candidates for removal.

.EXAMPLE
    ./Get-EntraDormantAccount.ps1 | Where-Object UserType -eq 'Member'

    Enabled dormant accounts, leaving out guests.
#>
[CmdletBinding()]
[OutputType([pscustomobject])]
param(
    [switch]$AdminOnly,

    [ValidateNotNullOrEmpty()]
    [string[]]$AdditionalPrefix,

    [ValidateRange(1, 1095)]
    [int]$InactiveDays = 30,

    [switch]$IncludeActive,

    [switch]$IncludeDisabled,

    [guid]$TenantId
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$defaultPrefixes = 'a-', 'ca-', 'admin-', 'adm-'
$requiredScopes = 'User.Read.All', 'AuditLog.Read.All'
$wantedTenant = if ($PSBoundParameters.ContainsKey('TenantId')) { "$TenantId" } else { $null }

function ConvertTo-UtcDate {
    # Graph represents "no sign-in" as null, an empty string or 0001-01-01. All become $null.
    param($Value)

    if ([string]::IsNullOrWhiteSpace([string]$Value)) { return $null }
    $date = if ($Value -is [datetime]) {
        $Value.ToUniversalTime()
    }
    else {
        [datetimeoffset]::Parse(
            [string]$Value, [cultureinfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal
        ).UtcDateTime
    }
    if ($date.Year -le 1) { return $null }
    $date
}

function Get-GraphUser {
    param([string]$Filter)

    $select = 'id,displayName,userPrincipalName,userType,accountEnabled,createdDateTime,onPremisesSyncEnabled,signInActivity'
    # 500 is the largest page Graph allows when signInActivity is selected.
    $uri = "/v1.0/users?`$select=$select&`$top=500"
    if ($Filter) { $uri += '&$filter=' + [uri]::EscapeDataString($Filter) }

    while ($uri) {
        Write-Verbose "GET $uri"
        $page = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType Hashtable
        $page['value']
        $uri = $page['@odata.nextLink']
    }
}

function Connect-Graph {
    $context = Get-MgContext
    if ($context) {
        $granted = @($context.Scopes)
        $canReadUsers = $granted -match '^(User|Directory)\.Read(Write)?\.All$'
        $rightTenant = -not $wantedTenant -or $context.TenantId -eq $wantedTenant
        if ($rightTenant -and $canReadUsers -and $granted -contains 'AuditLog.Read.All') { return $context }

        if ($context.AuthType -eq 'AppOnly') {
            throw "The current app-only session (tenant $($context.TenantId)) is for a different tenant or lacks: $($requiredScopes -join ', ')."
        }
    }

    $connect = @{ Scopes = $requiredScopes; NoWelcome = $true }
    if ($wantedTenant) { $connect.TenantId = $wantedTenant }
    Connect-MgGraph @connect | Out-Null
    Get-MgContext
}

# --- Work out which accounts to check ---------------------------------------------------------

$prefixes = @()
if ($AdminOnly -or $AdditionalPrefix) {
    # Splitting on commas lets 'svc-,t0-' work when called through pwsh -File.
    $prefixes = @(
        @($defaultPrefixes) + @($AdditionalPrefix -split ',') |
            ForEach-Object { "$_".Trim().ToLowerInvariant() } |
            Where-Object { $_ } |
            Select-Object -Unique
    )
}

$context = Connect-Graph
$scope = if ($IncludeDisabled) { 'enabled and disabled accounts' } else { 'enabled accounts' }
if ($prefixes) { $scope += " starting $($prefixes -join ', ')" }
Write-Information "Tenant $($context.TenantId): checking $scope" -InformationAction Continue

# --- Fetch ------------------------------------------------------------------------------------

# Keyed on id, because overlapping prefixes (a-, a-t0-) return the same account twice.
$users = @{}
try {
    if ($prefixes) {
        foreach ($prefix in $prefixes) {
            $filter = "startswith(userPrincipalName,'$($prefix.Replace("'", "''"))')"
            Get-GraphUser -Filter $filter | ForEach-Object { $users[$_['id']] = $_ }
        }
    }
    else {
        Get-GraphUser | ForEach-Object { $users[$_['id']] = $_ }
    }
}
catch {
    $detail = "$($_.Exception.Message) $($_.ErrorDetails)"
    if ($detail -match 'premium license') {
        throw 'Sign-in activity needs Entra ID P1 or P2, and this tenant does not appear to have it.'
    }
    if ($detail -match 'Forbidden|Authorization_RequestDenied') {
        throw "Access denied. Check consent for $($requiredScopes -join ' and '), and that you hold a role such as Global Reader. $detail"
    }
    throw
}

if ($users.Count -eq 0) {
    Write-Warning 'No matching accounts found.'
    return
}

# Missing data would otherwise make every account look unused.
if (-not ($users.Values | Where-Object { $_['signInActivity'] })) {
    Write-Warning 'Graph returned no sign-in activity for any account. Treat NeverUsed results as unconfirmed and check permissions and licensing.'
}

$checked = @($users.Values | Where-Object { $IncludeDisabled -or $_['accountEnabled'] })
$skipped = $users.Count - $checked.Count

# --- Classify ---------------------------------------------------------------------------------

$now = [datetime]::UtcNow
$cutoff = $now.AddDays(-$InactiveDays)

$results = foreach ($user in $checked) {
    $activity = $user['signInActivity'] ?? @{}
    $created = ConvertTo-UtcDate $user['createdDateTime']
    $lastSuccess = ConvertTo-UtcDate $activity['lastSuccessfulSignInDateTime']

    # These two include failed attempts.
    $lastAttempt = @(
        ConvertTo-UtcDate $activity['lastSignInDateTime']
        ConvertTo-UtcDate $activity['lastNonInteractiveSignInDateTime']
    ) | Where-Object { $_ } | Sort-Object -Descending | Select-Object -First 1

    $status = if ($lastSuccess) {
        if ($lastSuccess -ge $cutoff) { 'Active' } else { 'Dormant' }
    }
    elseif ($created -and $created -ge $cutoff) { 'New' }
    else { 'NeverUsed' }

    [pscustomobject]@{
        UserPrincipalName    = $user['userPrincipalName']
        DisplayName          = $user['displayName']
        Status               = $status
        DaysInactive         = if ($lastSuccess) { [int][math]::Floor(($now - $lastSuccess).TotalDays) } else { $null }
        LastSuccessfulSignIn = $lastSuccess
        LastAttemptedSignIn  = $lastAttempt ?? $null
        # Nobody has got in, but something tried within the window: stale credentials or an attack.
        RecentFailedAttempt  = [bool]($status -ne 'Active' -and $lastAttempt -and $lastAttempt -ge $cutoff)
        Enabled              = $user['accountEnabled']
        UserType             = $user['userType']
        OnPremisesSynced     = [bool]$user['onPremisesSyncEnabled']
        Created              = $created
        Id                   = $user['id']
    }
}

$counts = @{ Active = 0; Dormant = 0; NeverUsed = 0; New = 0 }
$results | ForEach-Object { $counts[$_.Status]++ }
Write-Information ("{0} checked over {1} days: {2} dormant, {3} never used, {4} active, {5} new{6}" -f
    $checked.Count, $InactiveDays, $counts.Dormant, $counts.NeverUsed, $counts.Active, $counts.New,
    $(if ($skipped) { "; $skipped disabled skipped" })) -InformationAction Continue

# Never-used accounts first, then longest inactive.
$results |
    Where-Object { $IncludeActive -or $_.Status -in 'Dormant', 'NeverUsed' } |
    Sort-Object @{ Expression = { $_.LastSuccessfulSignIn ?? [datetime]::MinValue } }, UserPrincipalName