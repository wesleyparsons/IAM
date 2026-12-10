<#
.SYNOPSIS
    Exports Entra ID users with display name, UPN, employee ID, enabled state,
    created date and disabled date, plus any accounts linked to them through a
    shared GUID held in an extension attribute.

.DESCRIPTION
    - Entra does not store a disable timestamp. The disabled date is taken from
      the Entra audit log ("Disable account" events, and optionally "Update user"
      events that set AccountEnabled to false). Audit logs are kept for 30 days
      (P1/P2), so accounts disabled before then show no date.
    - For accounts synced from AD the audit event records when Entra Connect
      synced the change, not when the account was disabled in AD. Use
      Export-ADUserLinks.ps1 for the real date on those accounts.
    - The link GUID can be read from either:
        * an on-premises extension attribute (extensionAttribute1-15), which is
          read from onPremisesExtensionAttributes, or
        * a directory extension attribute (extension_<appId>_<name>).
    - All dates are in UTC.

    Required Graph permissions: User.Read.All, AuditLog.Read.All
    Required modules: Microsoft.Graph.Authentication, Microsoft.Graph.Users,
                      Microsoft.Graph.Reports

.PARAMETER LinkAttribute
    The attribute that holds the link GUID, e.g. extensionAttribute10 or
    extension_1a2b3c..._adminLinkGuid.

.PARAMETER AuditDays
    How many days of audit log to search for disable events (1-30).

.PARAMETER ScanUpdateUserEvents
    Also searches "Update user" events for AccountEnabled being set to false.
    This catches disables that were not logged as "Disable account", but it can
    be slow in large tenants.

.PARAMETER TenantId
    Optional tenant ID or domain to connect to.

.PARAMETER OutputPath
    Path for the CSV file.

.EXAMPLE
    .\Export-EntraUserLinks.ps1 -LinkAttribute extensionAttribute10

.EXAMPLE
    .\Export-EntraUserLinks.ps1 -LinkAttribute extensionAttribute10 -ScanUpdateUserEvents -TenantId contoso.onmicrosoft.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$LinkAttribute,

    [ValidateRange(1, 30)]
    [int]$AuditDays = 30,

    [switch]$ScanUpdateUserEvents,

    [string]$TenantId,

    [string]$OutputPath = (Join-Path (Get-Location) ("Entra-User-Export-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmm')))
)

# --- Modules and connection --------------------------------------------------
foreach ($m in 'Microsoft.Graph.Authentication', 'Microsoft.Graph.Users', 'Microsoft.Graph.Reports') {
    if (-not (Get-Module -ListAvailable -Name $m)) {
        throw "Module $m is not installed. Run: Install-Module $m -Scope CurrentUser"
    }
    Import-Module $m -ErrorAction Stop
}

if (-not (Get-MgContext)) {
    $connectParams = @{
        Scopes    = @('User.Read.All', 'AuditLog.Read.All')
        NoWelcome = $true
    }
    if ($TenantId) { $connectParams.TenantId = $TenantId }
    Connect-MgGraph @connectParams -ErrorAction Stop
}
Write-Verbose ("Connected to tenant {0}" -f (Get-MgContext).TenantId)

# --- Helpers -----------------------------------------------------------------
$isOnPremExt = $LinkAttribute -match '^extensionAttribute([1-9]|1[0-5])$'

function Get-LinkValue {
    param($User)
    if ($isOnPremExt) {
        if ($User.OnPremisesExtensionAttributes) { return $User.OnPremisesExtensionAttributes.$LinkAttribute }
        return $null
    }
    return $User.AdditionalProperties[$LinkAttribute]
}

function ConvertTo-LinkKey {
    param($Value)
    if ($null -eq $Value) { return $null }
    $k = ("$Value" -replace '[{}\s]', '').ToLowerInvariant()
    if ($k) { $k } else { $null }
}

function ConvertTo-UtcDate {
    param($Value)
    if ($null -eq $Value) { return $null }
    $d = [datetime]$Value
    if ($d.Kind -eq [DateTimeKind]::Unspecified) { $d = [datetime]::SpecifyKind($d, [DateTimeKind]::Utc) }
    return $d.ToUniversalTime()
}

$fmt = 'yyyy-MM-dd HH:mm:ss'

# --- Users ---------------------------------------------------------------------
$selectProps = @(
    'id'
    'displayName'
    'userPrincipalName'
    'employeeId'
    'accountEnabled'
    'createdDateTime'
    'userType'
    'onPremisesSyncEnabled'
)
if ($isOnPremExt) { $selectProps += 'onPremisesExtensionAttributes' } else { $selectProps += $LinkAttribute }

Write-Host 'Retrieving users from Entra...'
$users = @(Get-MgUser -All -Property $selectProps -PageSize 999 -ErrorAction Stop)
Write-Host ("Retrieved {0} users." -f $users.Count)

# --- Link map ----------------------------------------------------------------
$byGuid = @{}
foreach ($u in $users) {
    $key = ConvertTo-LinkKey (Get-LinkValue $u)
    if (-not $key) { continue }
    if (-not $byGuid.ContainsKey($key)) {
        $byGuid[$key] = [System.Collections.Generic.List[object]]::new()
    }
    $byGuid[$key].Add($u)
}

# --- Disable events from the audit log ---------------------------------------
$since = (Get-Date).ToUniversalTime().AddDays(-$AuditDays).ToString('yyyy-MM-ddTHH:mm:ssZ')
$disableEvents = @{}   # user object ID -> latest disable event

function Add-DisableEvent {
    param($Evt)
    $target = $Evt.TargetResources | Where-Object { $_.Type -eq 'User' } | Select-Object -First 1
    if (-not $target -or -not $target.Id) { return }

    $by = if ($Evt.InitiatedBy.User.UserPrincipalName) { $Evt.InitiatedBy.User.UserPrincipalName }
          elseif ($Evt.InitiatedBy.App.DisplayName)    { $Evt.InitiatedBy.App.DisplayName }
          else                                         { $null }

    $time     = ConvertTo-UtcDate $Evt.ActivityDateTime
    $existing = $disableEvents[$target.Id]
    if (-not $existing -or $time -gt $existing.Time) {
        $disableEvents[$target.Id] = [pscustomobject]@{
            Time     = $time
            By       = $by
            Activity = $Evt.ActivityDisplayName
        }
    }
}

Write-Host "Reading 'Disable account' audit events for the last $AuditDays days..."
Get-MgAuditLogDirectoryAudit -All -Filter "activityDisplayName eq 'Disable account' and activityDateTime ge $since" -ErrorAction Stop |
    ForEach-Object { Add-DisableEvent $_ }

if ($ScanUpdateUserEvents) {
    Write-Host "Reading 'Update user' audit events for AccountEnabled changes (this can take a while)..."
    Get-MgAuditLogDirectoryAudit -All -Filter "activityDisplayName eq 'Update user' and activityDateTime ge $since" -ErrorAction Stop |
        ForEach-Object {
            $mp = $_.TargetResources | ForEach-Object { $_.ModifiedProperties } |
                  Where-Object { $_.DisplayName -eq 'AccountEnabled' }
            if ($mp -and ($mp.NewValue -match 'false')) { Add-DisableEvent $_ }
        }
}
Write-Host ("Found disable events for {0} accounts." -f $disableEvents.Count)

# --- Build output ------------------------------------------------------------
$i = 0
$results = foreach ($u in $users) {
    $i++
    if ($i % 500 -eq 0) {
        Write-Progress -Activity 'Processing users' -Status "$i of $($users.Count)" -PercentComplete (($i / $users.Count) * 100)
    }

    $key    = ConvertTo-LinkKey (Get-LinkValue $u)
    $linked = @()
    if ($key -and $byGuid.ContainsKey($key)) {
        $linked = @($byGuid[$key] | Where-Object { $_.Id -ne $u.Id })
    }
    $enabledLinks = @($linked | Where-Object { $_.AccountEnabled })

    $synced = [bool]$u.OnPremisesSyncEnabled
    $evt    = $null
    $source = $null
    if (-not $u.AccountEnabled) {
        $evt = $disableEvents[$u.Id]
        $source = if ($evt -and $synced)  { 'Entra audit log (sync time - check AD for actual date)' }
                  elseif ($evt)           { 'Entra audit log' }
                  elseif ($synced)        { "Not in last $AuditDays days - synced, check AD" }
                  else                    { "Not in last $AuditDays days of audit log" }
    }

    $created = ConvertTo-UtcDate $u.CreatedDateTime

    [pscustomobject]@{
        DisplayName             = $u.DisplayName
        UserPrincipalName       = $u.UserPrincipalName
        EmployeeID              = $u.EmployeeId
        UserType                = $u.UserType
        Source                  = if ($synced) { 'Synced from AD' } else { 'Cloud' }
        Enabled                 = [bool]$u.AccountEnabled
        CreatedUtc              = if ($created) { $created.ToString($fmt) } else { $null }
        DisabledUtc             = if ($evt) { $evt.Time.ToString($fmt) } else { $null }
        DisabledBy              = if ($evt) { $evt.By } else { $null }
        DisabledDateSource      = $source
        LinkGuid                = $key
        HasLinkedAccounts       = $linked.Count -gt 0
        LinkedAccountCount      = $linked.Count
        LinkedAccounts          = ($linked | ForEach-Object {
                                      '{0} ({1})' -f $_.UserPrincipalName, $(if ($_.AccountEnabled) { 'Enabled' } else { 'Disabled' })
                                  }) -join '; '
        GuidSetButNoMatch       = [bool]$key -and $linked.Count -eq 0
        DisabledWithEnabledLink = (-not $u.AccountEnabled) -and $enabledLinks.Count -gt 0
        ObjectId                = $u.Id
    }
}
Write-Progress -Activity 'Processing users' -Completed

$results | Sort-Object DisplayName | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8

# --- Summary -------------------------------------------------------------------
Write-Host ''
Write-Host "Exported $($results.Count) users to $OutputPath"
Write-Host ("  Disabled                         : {0}" -f @($results | Where-Object { -not $_.Enabled }).Count)
Write-Host ("  Disabled with audit date         : {0}" -f @($results | Where-Object { $_.DisabledUtc }).Count)
Write-Host ("  With link GUID                   : {0}" -f @($results | Where-Object { $_.LinkGuid }).Count)
Write-Host ("  With linked accounts             : {0}" -f @($results | Where-Object { $_.HasLinkedAccounts }).Count)
Write-Host ("  GUID set but no matching account : {0}" -f @($results | Where-Object { $_.GuidSetButNoMatch }).Count)
Write-Host ("  Disabled but linked acct enabled : {0}" -f @($results | Where-Object { $_.DisabledWithEnabledLink }).Count) -ForegroundColor Yellow