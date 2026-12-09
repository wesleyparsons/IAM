<#
.SYNOPSIS
    Exports AD users with display name, UPN, employee ID, enabled state, created date and
    disabled date, plus any accounts linked to them through a shared GUID held
    in an extension attribute.

.DESCRIPTION
    - Disabled date comes from the replication metadata of userAccountControl
      (msDS-ReplAttributeMetaData). It is the time UAC last changed, which is
      the disable in almost all cases. If another UAC flag was changed after
      the account was disabled, the date shown will be that later change.
    - All accounts in the domain that share a link GUID are grouped together.
      This includes accounts outside -SearchBase, so if you export only
      standard users their admin accounts are still matched.
    - All dates are in UTC.

.PARAMETER LinkAttribute
    The attribute that holds the link GUID, e.g. extensionAttribute10.

.PARAMETER Server
    The DC to query. The default is a discovered DC. Use one DC for the whole
    run so the results are consistent.

.PARAMETER SearchBase
    Optional OU to limit which users are exported.

.PARAMETER OutputPath
    Path for the CSV file.

.EXAMPLE
    .\Export-ADUserLinks.ps1 -LinkAttribute extensionAttribute10

.EXAMPLE
    .\Export-ADUserLinks.ps1 -LinkAttribute extensionAttribute10 -Server DC01 -SearchBase "OU=Staff,DC=corp,DC=local"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string]$LinkAttribute,

    [string]$Server,

    [string]$SearchBase,

    [string]$OutputPath = (Join-Path (Get-Location) ("AD-User-Export-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmm')))
)

Import-Module ActiveDirectory -ErrorAction Stop

if (-not $Server) {
    $Server = (Get-ADDomainController -Discover -ErrorAction Stop).HostName | Select-Object -First 1
}
Write-Verbose "Querying $Server"

$props = @(
    'DisplayName'
    'UserPrincipalName'
    'EmployeeID'
    'whenCreated'
    'msDS-ReplAttributeMetaData'
    $LinkAttribute
)

# --- Users to export -------------------------------------------------------
$getParams = @{
    Filter         = '*'
    Properties     = $props
    Server         = $Server
    ResultPageSize = 1000
    ErrorAction    = 'Stop'
}
if ($SearchBase) { $getParams.SearchBase = $SearchBase }

Write-Host "Retrieving users from $Server..."
$users = @(Get-ADUser @getParams)
Write-Host ("Retrieved {0} users." -f $users.Count)

# --- Pool of accounts used for link matching (whole domain) ----------------
if ($SearchBase) {
    Write-Host "Retrieving linked accounts from the whole domain..."
    $linkPool = @(Get-ADUser -LDAPFilter "($LinkAttribute=*)" -Properties $LinkAttribute -Server $Server -ResultPageSize 1000 -ErrorAction Stop)
} else {
    $linkPool = $users
}

function ConvertTo-LinkKey {
    param($Value)
    if ($null -eq $Value) { return $null }
    $k = ("$Value" -replace '[{}\s]', '').ToLowerInvariant()
    if ($k) { $k } else { $null }
}

$byGuid = @{}
foreach ($acct in $linkPool) {
    $key = ConvertTo-LinkKey $acct.$LinkAttribute
    if (-not $key) { continue }
    if (-not $byGuid.ContainsKey($key)) {
        $byGuid[$key] = [System.Collections.Generic.List[object]]::new()
    }
    $byGuid[$key].Add($acct)
}

# --- Disabled date from userAccountControl replication metadata ------------
function Get-UacLastChangeUtc {
    param($User)

    foreach ($entry in $User.'msDS-ReplAttributeMetaData') {
        if ($entry -notmatch 'userAccountControl') { continue }
        try {
            $md = ([xml]($entry -replace "`0", '')).DS_REPL_ATTR_META_DATA
            if ($md.pszAttributeName -eq 'userAccountControl') {
                return [datetime]::Parse(
                    $md.ftimeLastOriginatingChange,
                    [Globalization.CultureInfo]::InvariantCulture,
                    [Globalization.DateTimeStyles]::AdjustToUniversal
                )
            }
        } catch { }
    }

    # Fallback if the constructed attribute was not returned
    $m = Get-ADReplicationAttributeMetadata -Object $User.DistinguishedName -Server $Server -Properties userAccountControl -ErrorAction SilentlyContinue
    if ($m) { return $m.LastOriginatingChangeTime.ToUniversalTime() }
    return $null
}

# --- Build output ------------------------------------------------------------
$fmt = 'yyyy-MM-dd HH:mm:ss'
$i = 0

$results = foreach ($u in $users) {
    $i++
    if ($i % 250 -eq 0) {
        Write-Progress -Activity 'Processing users' -Status "$i of $($users.Count)" -PercentComplete (($i / $users.Count) * 100)
    }

    $key    = ConvertTo-LinkKey $u.$LinkAttribute
    $linked = @()
    if ($key -and $byGuid.ContainsKey($key)) {
        $linked = @($byGuid[$key] | Where-Object { $_.ObjectGUID -ne $u.ObjectGUID })
    }

    $disabledUtc = $null
    if (-not $u.Enabled) { $disabledUtc = Get-UacLastChangeUtc $u }

    $enabledLinks = @($linked | Where-Object { $_.Enabled })

    [pscustomobject]@{
        DisplayName             = $u.DisplayName
        SamAccountName          = $u.SamAccountName
        UserPrincipalName       = $u.UserPrincipalName
        EmployeeID              = $u.EmployeeID
        Enabled                = $u.Enabled
        CreatedUtc              = if ($u.whenCreated) { $u.whenCreated.ToUniversalTime().ToString($fmt) } else { $null }
        DisabledUtc             = if ($disabledUtc) { $disabledUtc.ToString($fmt) } else { $null }
        LinkGuid                = $key
        HasLinkedAccounts       = $linked.Count -gt 0
        LinkedAccountCount      = $linked.Count
        LinkedAccounts          = ($linked | ForEach-Object {
                                      '{0} [{1}] ({2})' -f $_.SamAccountName, $_.UserPrincipalName, $(if ($_.Enabled) { 'Enabled' } else { 'Disabled' })
                                  }) -join '; '
        GuidSetButNoMatch       = [bool]$key -and $linked.Count -eq 0
        DisabledWithEnabledLink = (-not $u.Enabled) -and $enabledLinks.Count -gt 0
        DistinguishedName       = $u.DistinguishedName
    }
}
Write-Progress -Activity 'Processing users' -Completed

$results | Sort-Object DisplayName | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8

# --- Summary -------------------------------------------------------------------
Write-Host ''
Write-Host "Exported $($results.Count) users to $OutputPath"
Write-Host ("  Disabled                         : {0}" -f @($results | Where-Object { -not $_.Enabled }).Count)
Write-Host ("  With link GUID                   : {0}" -f @($results | Where-Object { $_.LinkGuid }).Count)
Write-Host ("  With linked accounts             : {0}" -f @($results | Where-Object { $_.HasLinkedAccounts }).Count)
Write-Host ("  GUID set but no matching account : {0}" -f @($results | Where-Object { $_.GuidSetButNoMatch }).Count)
Write-Host ("  Disabled but linked acct enabled : {0}" -f @($results | Where-Object { $_.DisabledWithEnabledLink }).Count) -ForegroundColor Yellow