#Requires -Modules Microsoft.Graph.Authentication, Microsoft.Graph.Users
<#
.SYNOPSIS
    Entra ID version of Get-DuplicateNameAccounts. Groups users by base display name
    ("First Last") and lists every account sharing it, e.g. "First Last - Admin",
    showing enabled/disabled and whether each is synced or cloud-only.
    Read-only.

.NOTES
    Base name = text before " - " if present, otherwise the first two words of displayName.
    Permissions: User.Read.All. -IncludeSignIn also needs AuditLog.Read.All and Entra ID P1/P2.
    Guests are excluded unless -IncludeGuests is used.
#>
param(
    [switch]$IncludeSignIn,
    [switch]$IncludeGuests,
    [string]$OutputPath = ".\EntraDuplicateNameAccounts_$(Get-Date -Format yyyyMMdd_HHmm).csv"
)

$scopes = @('User.Read.All')
if ($IncludeSignIn) { $scopes += 'AuditLog.Read.All' }
Connect-MgGraph -Scopes $scopes -NoWelcome

$props = 'id','displayName','userPrincipalName','accountEnabled','onPremisesSyncEnabled','userType','createdDateTime'
if ($IncludeSignIn) { $props += 'signInActivity' }

$getParams = @{ All = $true; Property = $props }
if (-not $IncludeGuests) { $getParams.Filter = "userType eq 'Member'" }

Write-Host 'Retrieving users from Entra ID...' -ForegroundColor Cyan
$users = Get-MgUser @getParams | Where-Object DisplayName | ForEach-Object {
    $name = ($_.DisplayName -replace '[–—]', '-' -replace '\s+', ' ').Trim()
    $base = if ($name -match '^(.+?)\s+-\s*') { $Matches[1] } else { ($name -split ' ')[0..1] -join ' ' }
    [pscustomobject]@{
        BaseName          = $base
        DisplayName       = $_.DisplayName
        UserPrincipalName = $_.UserPrincipalName
        Enabled           = $_.AccountEnabled
        Source            = if ($_.OnPremisesSyncEnabled) { 'Synced' } else { 'CloudOnly' }
        IsStandard        = ($name -eq $base)
        LastSignIn        = if ($IncludeSignIn) { $_.SignInActivity.LastSignInDateTime } else { $null }
        Created           = $_.CreatedDateTime
        Id                = $_.Id
    }
}
Write-Host ("  {0:N0} users retrieved." -f @($users).Count)

$report = $users | Group-Object { $_.BaseName.ToLowerInvariant() } | Where-Object Count -gt 1 | ForEach-Object {
    $standard = $_.Group | Where-Object IsStandard
    $stdState = if (-not $standard) { 'None' }
                elseif ($standard | Where-Object Enabled) { 'Enabled' }
                else { 'Disabled' }
    $trailEnabled = [bool]($_.Group | Where-Object { -not $_.IsStandard -and $_.Enabled })
    $gap = ($stdState -ne 'Enabled') -and $trailEnabled

    $_.Group | Sort-Object { -not $_.IsStandard }, DisplayName | ForEach-Object {
        $_ | Add-Member -NotePropertyName StandardAccount -NotePropertyValue $stdState -PassThru |
             Add-Member -NotePropertyName Gap -NotePropertyValue $gap -PassThru
    }
}

$report = $report | Sort-Object @{ Expression = 'Gap'; Descending = $true }, BaseName
$report | Select-Object Gap, BaseName, DisplayName, UserPrincipalName, Enabled, Source, IsStandard, StandardAccount, LastSignIn, Created, Id |
    Export-Csv $OutputPath -NoTypeInformation -Encoding UTF8

$gaps = $report | Where-Object Gap
$cloudOnlyGaps = $gaps | Where-Object { -not $_.IsStandard -and $_.Enabled -and $_.Source -eq 'CloudOnly' }
Write-Host ("{0} name groups with more than one account; {1} gap groups; {2} enabled cloud-only trailed accounts in gap groups." -f
    ($report | Select-Object -ExpandProperty BaseName -Unique).Count,
    ($gaps   | Select-Object -ExpandProperty BaseName -Unique).Count,
    @($cloudOnlyGaps).Count) -ForegroundColor Cyan

$gaps | Format-Table DisplayName, UserPrincipalName, Enabled, Source, IsStandard -GroupBy BaseName -AutoSize
Write-Host "Full report: $OutputPath" -ForegroundColor Green