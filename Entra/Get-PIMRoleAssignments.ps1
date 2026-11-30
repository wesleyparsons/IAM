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
