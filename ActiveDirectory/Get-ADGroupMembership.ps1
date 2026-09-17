<#
.SYNOPSIS
    Reads a CSV of AD groups and exports the members of each group to a CSV,
    with group name, member display name, member UPN and enabled state.

.DESCRIPTION
    For each group listed in the input CSV, the script resolves the group in
    Active Directory and enumerates its members. Each member is written as a
    row containing:
        - Group Name
        - Member Name        (display name / name)
        - Member UPN         (userPrincipalName; blank for non-user objects)
        - Enabled            (True/False for user objects; blank otherwise)

    The input CSV can use any of the common column headers for the group
    identifier (GroupName, Group, Name, SamAccountName, Identity, DN,
    DistinguishedName) — the first one found is used. If the CSV has no header
    row, pass -NoHeader and the first column is treated as the group name.

    Members that are themselves groups, computers or contacts are still listed;
    the Enabled column is populated only for user objects. Use -Recursive to
    expand nested groups down to their individual users.

.PARAMETER InputCsv
    Path to the CSV listing the groups to process.

.PARAMETER OutputCsv
    Path for the results CSV. Defaults to .\GroupMembership_<timestamp>.csv

.PARAMETER Server
    Optional domain controller / domain to target (passed to -Server).

.PARAMETER Recursive
    Expand nested groups to their underlying user objects instead of listing
    the immediate members.

.PARAMETER NoHeader
    Treat the input CSV as headerless; the first column is the group name.

.EXAMPLE
    .\Get-ADGroupMembership.ps1 -InputCsv .\groups.csv

.EXAMPLE
    .\Get-ADGroupMembership.ps1 -InputCsv .\groups.csv -OutputCsv .\members.csv -Recursive

.NOTES
    Requires the ActiveDirectory module (RSAT). Run under an account with read
    access to the relevant groups and user objects.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InputCsv,

    [Parameter(Mandatory = $false)]
    [string]$OutputCsv = ".\GroupMembership_{0:yyyyMMdd_HHmmss}.csv" -f (Get-Date),

    [Parameter(Mandatory = $false)]
    [string]$Server,

    [switch]$Recursive,

    [switch]$NoHeader
)

# --- Prerequisites -----------------------------------------------------------
if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
    throw "The ActiveDirectory module is not available. Install RSAT / the AD PowerShell module and try again."
}
Import-Module ActiveDirectory -ErrorAction Stop

if (-not (Test-Path -LiteralPath $InputCsv)) {
    throw "Input CSV not found: $InputCsv"
}

# Splat -Server only when supplied so we don't force a target unnecessarily.
$adParams = @{}
if ($Server) { $adParams['Server'] = $Server }

# --- Read the input CSV and work out the group-name column -------------------
if ($NoHeader) {
    $rows = Import-Csv -LiteralPath $InputCsv -Header 'GroupName'
    $groupColumn = 'GroupName'
}
else {
    $rows = Import-Csv -LiteralPath $InputCsv
    if (-not $rows) { throw "Input CSV is empty: $InputCsv" }

    $candidateColumns = @('GroupName', 'Group', 'Name', 'SamAccountName',
                          'Identity', 'DN', 'DistinguishedName')
    $availableColumns = $rows[0].PSObject.Properties.Name
    $groupColumn = $candidateColumns | Where-Object { $availableColumns -contains $_ } |
                   Select-Object -First 1

    if (-not $groupColumn) {
        # Fall back to the first column in the file.
        $groupColumn = $availableColumns | Select-Object -First 1
        Write-Warning "No recognised group column header found; using first column '$groupColumn'."
    }
}

Write-Host "Reading groups from column '$groupColumn'..." -ForegroundColor Cyan

$results = New-Object System.Collections.Generic.List[object]

# --- Process each group ------------------------------------------------------
foreach ($row in $rows) {
    $groupName = ("{0}" -f $row.$groupColumn).Trim()
    if ([string]::IsNullOrWhiteSpace($groupName)) { continue }

    Write-Host "Processing group: $groupName" -ForegroundColor Green

    # Confirm the group exists before enumerating members.
    try {
        $group = Get-ADGroup -Identity $groupName @adParams -ErrorAction Stop
    }
    catch {
        Write-Warning "Group not found or not accessible: '$groupName' - $($_.Exception.Message)"
        $results.Add([pscustomobject]@{
            'Group Name'  = $groupName
            'Member Name' = '<GROUP NOT FOUND>'
            'Member UPN'  = ''
            'Enabled'     = ''
        })
        continue
    }

    # Get members (recursive expands nested groups down to leaf objects).
    try {
        if ($Recursive) {
            $members = Get-ADGroupMember -Identity $group -Recursive @adParams -ErrorAction Stop
        }
        else {
            $members = Get-ADGroupMember -Identity $group @adParams -ErrorAction Stop
        }
    }
    catch {
        Write-Warning "Could not enumerate members of '$groupName' - $($_.Exception.Message)"
        $results.Add([pscustomobject]@{
            'Group Name'  = $group.Name
            'Member Name' = '<COULD NOT ENUMERATE MEMBERS>'
            'Member UPN'  = ''
            'Enabled'     = ''
        })
        continue
    }

    if (-not $members) {
        # Empty group - still record it so it isn't silently dropped.
        $results.Add([pscustomobject]@{
            'Group Name'  = $group.Name
            'Member Name' = '<NO MEMBERS>'
            'Member UPN'  = ''
            'Enabled'     = ''
        })
        continue
    }

    foreach ($member in $members) {
        $upn     = ''
        $enabled = ''
        $name    = $member.Name

        # UPN and Enabled only make sense for user objects; look them up.
        if ($member.objectClass -eq 'user') {
            try {
                $user = Get-ADUser -Identity $member.distinguishedName `
                                   -Properties Enabled, UserPrincipalName, DisplayName @adParams -ErrorAction Stop
                $upn     = $user.UserPrincipalName
                $enabled = $user.Enabled
                if ($user.DisplayName) { $name = $user.DisplayName }
            }
            catch {
                Write-Warning "Could not read user '$($member.Name)' - $($_.Exception.Message)"
            }
        }

        $results.Add([pscustomobject]@{
            'Group Name'  = $group.Name
            'Member Name' = $name
            'Member UPN'  = $upn
            'Enabled'     = $enabled
        })
    }
}

# --- Export ------------------------------------------------------------------
$results | Export-Csv -LiteralPath $OutputCsv -NoTypeInformation -Encoding UTF8

Write-Host ""
Write-Host ("Done. {0} rows written to: {1}" -f $results.Count, $OutputCsv) -ForegroundColor Cyan