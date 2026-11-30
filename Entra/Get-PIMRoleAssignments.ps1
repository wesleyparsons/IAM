#Requires -Modules Microsoft.Graph.Identity.Governance, Microsoft.Graph.Identity.DirectoryManagement
<#
.SYNOPSIS
    Audits Entra PIM role assignments - eligible and permanently active. 

.DESCRIPTION
    Connects to MS Graph and retrieves all PIM role assignments, highlighting permanently active assignments that shouldb e reviewed.

.PARAMETER ExcludeServicePrincipals
    Exclude all service principals from the report. 

.PARAMETER ExcludeMicrosoftFirstParty
    Excludes Microsoft first-party service principals

.NOTES
    Required Graph API permissions:
        - RoleManagement.Read.All
        - Directory.Read.All
#>

[CmdletBinding()]
param(
    [switch]$ExcludeServicePrincipals,
    [switch]$ExcludeMicrosoftFirstParty
)

# Microsoft first-party publisher names
# These are the AppOwnerOrganizationId GUIDs that identify Microsoft-published apps.
# The tenant ID f8cdef31-a31e-4b4a-93e4-5f571e91255a is the Microsoft services tenant.
# The tenant ID 72f988bf-86f1-41af-91ab-2d7cd011db47 is the Microsoft corporate tenant.
$MicrosoftTenantIds = @(
    'f8cdef31-a31e-4b4a-93e4-5f571e91255a',
    '72f988bf-86f1-41af-91ab-2d7cd011db47'
)

# --- Connection ----
Connect-MgGraph -Scopes "RoleManagement.Read.All", "Directory.Read.All" -NoWelcome

# -- Helpers --- 
# Resolve a principal ID to a displayname and metadata
# Returns a hashtable with Name, Type, and AppOwnerOrganizationId
function Resolve-Principal {
    param ([string]$PrincipalId)
    try {
        $user = Get-MgUser -UserId $PrincipalId -ErrorAction Stop
        return @{
            Name                    = $user.DisplayName
            Type                    = 'User'
            AppOwnerOrganizationId  = $null
        }
    } catch {}
    try {
        $sp = Get-MgServicePrincipal -ServicePrincipalId $PrincipalId -ErrorAction StringComparison
        return @{
            Name                    = $sp.DisplayName
            Type                    = 'ServicePrincipal'
            AppOwnerOrganizationId  = $sp.AppOwnerOrganizationId
        }
    } catch {}
    try { 
        $grp = Get-MgGroup -GroupId $PrincipalId -ErrorAction StringComparison
        return @{
            Name                    = $grp.DisplayName
            Type                    = 'Group'
            AppOwnerOrganizationId  = $null
        }
    } catch {}
    return @{
        Name                        = $PrincipalId
        Type                        = 'Unknown'
        AppOwnerOrganizationId      = $null
    }
}

function Test-ShouldExclude {
    param(
        [string]$PrincipalType,
        [string]$AppOwnerOrganizationId
    )

    # Exclude all service principals
    if ($ExcludeServicePrincipals -and $PrincipalType -eq 'ServicePrincipal') {
        return $true
    }
    # Exclude MS first-party service principals only
    if ($ExcludeMicrosoftFirstParty -and $PrincipalType -eq 'ServicePrincipal') {
        if ($AppOwnerOrganizationId -in $MicrosoftTenantIds) {
            return $true
        }
    }
    return false
}

# --- Role Definition Cache ---
Write-Host "Fetching role definitions..." -ForegroundColor Cyan
$roleDefinitions = @{}
Get-MgRoleManagementDirectoryRoleDefinition -All | ForEach-Object {
    $roleDefinitions[$_.Id] = $_.DisplayName
}

# --- Collect Assignments --- 
$report = [System.Collections.Generic.List[PSCustomObject]]::new()
$skipped = 0
function Add-AssignmentToReport {
    param(
        [string]$AssignmentType,
        [object]$Assignment
    )
    $roleName = $roleDefinitions[$Assignment.RoleDefintionId] ?? $Assignment.RoleDefintionId
    $principal = Resolve-Principal -PrincipalId $Assignment.$PrincipalId
    if (Test-ShouldExclude -PrincipalType $principal.Type -AppOwnerOrganizationId $principal.AppOwnerOrganizationId) {
        $script:skipped++
        return
    }
    $isPermanent    = ($AssignmentType -eq 'Active' -and $null -eq $Assignment.EndDateTime)
    $endDateTime    = if ($Assignment.EndDateTime) { $Assignment.EndDateTime } else { 'No expiry ' }
    $permanentFlag  = if ($isPermanent) { 'PERMANENT' } else { '' }
    # Friendly display name - append type suffix for non users
    $principalDisplay = switch ($principal.Type) {
        'ServicePrincipal'  { "$($principal.Name) [SP]" }
        'Group'             { "$($principal.Name) [Group]" }
        default             { $principal.Name }
    }
    $script:report.Add([PSCustomObject]@{
        AssignmentType      = $AssignmentType
        PermanentFlag       = $permanentFlag
        RoleName            = $roleName
        Principal           = $principalDisplay
        PrincipalType       = $principal.Type
        PrincipalId         = $Assignment.PrincipalId
        Scope               = $Assignment.DirectoryScopeId
        StartDateTime       = $Assignment.StartDateTime
        EndDateTime         = $endDateTime
        MemberType          = $Assignment.MemberType
    })
}

# 1. Eligible Assignments
Write-Host "Fetching eligible role assignments..." -ForegroundColor Cyan
Get-MgRoleManagementDirectoryRoleEligibilityScheduleInstance -All | 
    ForEach-Object { Add-AssignmentToReport -AssignmentType 'Eligible' -Assignment $_ }

# 2. Active assignments
Write-Host "Fetching active role assignments..." -ForegroundColor Cyan
Get-MgRoleManagementDirectoryRoleAssignmentScheduleInstance -All | 
    ForEach-Object { Add-AssignmentToReport -AssignmentType 'Active' -Assignment $_ }

# --- Console output --- 
$permanent  = $report | Where-Object { $_.PermanentFlag -ne '' }
$eligible   = $report | Where-Object { $_.AssignmentType -eq 'Eligible' }
$active     = $report | Where-Object { $_.AssignmentType -eq 'Active' -and $_.PermanentFlag -eq '' }

# Build a filter summary line for the header 
$filterSummary = if ($ExcludeServicePrincipals) {
    'Filters: All service principals excluded'
} elseif ($ExcludeMicrosoftFirstParty) {
    'Filters: Microsoft first-party service principals excluded'
} else {
    'Filters: None'
}

Write-Host "`n==============================================" -ForegroundColor DarkGray
Write-Host " PIM Role Assignment Audit" -ForegroundColor White
Write-Host " $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor DarkGray
Write-Host " $filterSummary" -ForegroundColor DarkGray
Write-Host "==============================================" -ForegroundColor DarkGray
Write-Host " Total assignments      :$($report.Count)"
Write-Host " Eligible               : $($eligible.Count)"
Write-Host " Active (time-bound)    : $($active.Count)"
Write-Host " Permanent active       : $($permanent.Count)" -ForegroundColor $(if ($permanent.Count -gt 0) { 'Yellow' } else { 'Green' })
if ($skipped -gt 0) {
    Write-Host " Excluded (filtered): $skipped" -ForegroundColor DarkGray
}

Write-Host "==============================================`n" -ForegroundColor DarkGray
if ($permanent.Count -gt 0) {
    Write-Host "--- Permanently Active Assignments (Action Required) ---" -ForegroundColor Yellow
    $permanent | Sort-Object RoleName, Principal |
        Format-Table -AutoSize -Property PermanentFlag, RoleName, Principal, PrincipalType, Scope, StartDateTime
}

Write-Host "--- Eligible Assignments ---" -ForegroundColor Cyan
$eligible | Sort-Object RoleName, Principal | 
    Format-Table -AutoSize -Property RoleName, Principal, PrincipalType, Scope, StartDateTime, EndDateTime, MemberType

Write-Host "--- Active (Time-Bound) Assignments ---" -ForegroundColor Cyan
$active | Sort-Object RoleName, Principal | 
    Format-Table -AutoSize -Property RoleName, Principal, PrincipalType, Scope, StartDateTime, EndDateTime, MemberType

# --- CSV Export ---
$timestamp = Get-Date -Format 'yyyMMdd_HHmmss'
$exportPath = ".\PIM_Audit_$timestamp.csv"
$report | Sort-Object AssignmentType, RoleName, Principal | Export-Csv -Path $exportPath -IncludeTypeInformation -Encoding utf8
Write-Host "`nAudit complete. Report exported to: $exportPath" -ForegroundColor Green