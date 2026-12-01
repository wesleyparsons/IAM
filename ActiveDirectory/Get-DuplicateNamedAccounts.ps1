#Requires -Modules ActiveDirectory
<#
.SYNOPSIS
    Groups AD users by base name ("First Last") and lists every account that shares it,
    e.g. "First Last", "First Last - Admin", "First Last Admin", showing enabled/disabled.
    Read-only.

.NOTES
    Base name = text before " - " if present, otherwise the first two words of the name.
    Three-part names ("Mary Ann Smith") are grouped on the first two words, so check
    those by eye.
#>
param(
    [string]$SearchBase,
    [string]$OutputPath = ".\DuplicateNameAccounts_$(Get-Date -Format yyyyMMdd_HHmm).csv"
)

$params = @{ Filter = '*'; Properties = 'DisplayName','LastLogonDate' }
if ($SearchBase) { $params.SearchBase = $SearchBase }

$users = Get-ADUser @params | ForEach-Object {
    $name = ($_.Name -replace '[–—]', '-' -replace '\s+', ' ').Trim()
    $base = if ($name -match '^(.+?)\s+-\s*') { $Matches[1] } else { ($name -split ' ')[0..1] -join ' ' }
    [pscustomobject]@{
        BaseName      = $base
        Name          = $_.Name
        SamAccountName= $_.SamAccountName
        Enabled       = $_.Enabled
        IsStandard    = ($name -eq $base)
        LastLogonDate = $_.LastLogonDate
        OU            = $_.DistinguishedName -replace '^CN=.+?(?<!\\),', ''
    }
}

$report = $users | Group-Object BaseName | Where-Object Count -gt 1 | ForEach-Object {
    $standard  = $_.Group | Where-Object IsStandard
    $stdState  = if (-not $standard) { 'None' }
                 elseif ($standard | Where-Object Enabled) { 'Enabled' }
                 else { 'Disabled' }
    $trailEnabled = [bool]($_.Group | Where-Object { -not $_.IsStandard -and $_.Enabled })
    $gap = ($stdState -ne 'Enabled') -and $trailEnabled

    $_.Group | Sort-Object { -not $_.IsStandard }, Name | ForEach-Object {
        $_ | Add-Member -NotePropertyName StandardAccount -NotePropertyValue $stdState -PassThru |
             Add-Member -NotePropertyName Gap -NotePropertyValue $gap -PassThru
    }
}

$report = $report | Sort-Object @{ Expression = 'Gap'; Descending = $true }, BaseName
$report | Select-Object Gap, BaseName, Name, SamAccountName, Enabled, IsStandard, StandardAccount, LastLogonDate, OU |
    Export-Csv $OutputPath -NoTypeInformation -Encoding UTF8

$gaps = $report | Where-Object Gap
Write-Host ("{0} name groups with more than one account; {1} groups where the standard account is disabled/missing but a trailed account is enabled." -f
    ($report | Select-Object -ExpandProperty BaseName -Unique).Count,
    ($gaps | Select-Object -ExpandProperty BaseName -Unique).Count) -ForegroundColor Cyan

$gaps | Format-Table BaseName, Name, SamAccountName, Enabled, IsStandard -GroupBy BaseName -AutoSize
Write-Host "Full report: $OutputPath" -ForegroundColor Green