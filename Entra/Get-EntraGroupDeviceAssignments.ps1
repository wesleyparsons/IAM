<#
.SYNOPSIS
    Lists the devices in an Entra ID group and who each device is assigned to.

.DESCRIPTION
    For every device in the group, returns:
      - Entra device details (name, OS, trust type, enabled, last sign-in)
      - Entra registered owner(s) / registered user(s)
      - Intune primary user (if the device is Intune-managed)

.PARAMETER GroupName
    Display name of the group. Use GroupId instead if names aren't unique.

.PARAMETER GroupId
    Object ID of the group.

.PARAMETER IncludeNested
    Include devices from nested groups (transitive membership).

.PARAMETER CsvPath
    Optional path to export results to CSV.

.EXAMPLE
    .\Get-EntraGroupDeviceAssignments.ps1 -GroupName "SG-Intune-Kiosk-Devices"

.EXAMPLE
    .\Get-EntraGroupDeviceAssignments.ps1 -GroupId 00000000-0000-0000-0000-000000000000 -IncludeNested -CsvPath .\devices.csv

.NOTES
    Requires: Microsoft.Graph.Authentication, Microsoft.Graph.Groups,
              Microsoft.Graph.Identity.DirectoryManagement,
              Microsoft.Graph.DeviceManagement
    Install-Module Microsoft.Graph -Scope CurrentUser
#>
[CmdletBinding(DefaultParameterSetName = 'ByName')]
param(
    [Parameter(Mandatory, ParameterSetName = 'ByName')]
    [string]$GroupName,

    [Parameter(Mandatory, ParameterSetName = 'ById')]
    [string]$GroupId,

    [switch]$IncludeNested,

    [string]$CsvPath
)

$ErrorActionPreference = 'Stop'

# --- Connect ---------------------------------------------------------------
$scopes = @(
    'GroupMember.Read.All'
    'Device.Read.All'
    'User.ReadBasic.All'
    'DeviceManagementManagedDevices.Read.All'
)

if (-not (Get-MgContext)) {
    Connect-MgGraph -Scopes $scopes -NoWelcome
}

# --- Resolve group ---------------------------------------------------------
if ($PSCmdlet.ParameterSetName -eq 'ByName') {
    $escaped = $GroupName.Replace("'", "''")
    $groups  = @(Get-MgGroup -Filter "displayName eq '$escaped'" -Property Id, DisplayName)

    if ($groups.Count -eq 0) { throw "No group found with display name '$GroupName'." }
    if ($groups.Count -gt 1) {
        $groups | Format-Table Id, DisplayName | Out-String | Write-Host
        throw "Multiple groups named '$GroupName'. Re-run with -GroupId."
    }
    $group = $groups[0]
}
else {
    $group = Get-MgGroup -GroupId $GroupId -Property Id, DisplayName
}

Write-Host "Group: $($group.DisplayName) ($($group.Id))" -ForegroundColor Cyan

# --- Get device members ----------------------------------------------------
$deviceProps = 'Id,DeviceId,DisplayName,OperatingSystem,OperatingSystemVersion,TrustType,AccountEnabled,ApproximateLastSignInDateTime,IsManaged,IsCompliant'

$devices = if ($IncludeNested) {
    Get-MgGroupTransitiveMemberAsDevice -GroupId $group.Id -All -Property $deviceProps
}
else {
    Get-MgGroupMemberAsDevice -GroupId $group.Id -All -Property $deviceProps
}

$devices = @($devices)
if ($devices.Count -eq 0) {
    Write-Warning "No device members found in '$($group.DisplayName)'."
    return
}

Write-Host "Found $($devices.Count) device(s). Resolving assignments..." -ForegroundColor Cyan

# --- Build results ---------------------------------------------------------
$results = foreach ($dev in $devices) {

    # Entra registered owners (the user who joined/registered the device)
    $owners = @(Get-MgDeviceRegisteredOwner -DeviceId $dev.Id -All -ErrorAction SilentlyContinue |
        ForEach-Object { $_.AdditionalProperties['userPrincipalName'] } |
        Where-Object { $_ })

    # Entra registered users
    $regUsers = @(Get-MgDeviceRegisteredUser -DeviceId $dev.Id -All -ErrorAction SilentlyContinue |
        ForEach-Object { $_.AdditionalProperties['userPrincipalName'] } |
        Where-Object { $_ })

    # Intune managed device -> primary user (matched on Entra deviceId)
    $intune = $null
    if ($dev.DeviceId) {
        $intune = Get-MgDeviceManagementManagedDevice `
            -Filter "azureADDeviceId eq '$($dev.DeviceId)'" `
            -Property Id, DeviceName, UserPrincipalName, UserDisplayName, ComplianceState, LastSyncDateTime, SerialNumber `
            -ErrorAction SilentlyContinue |
            Select-Object -First 1
    }

    [PSCustomObject]@{
        DeviceName           = $dev.DisplayName
        OS                   = $dev.OperatingSystem
        OSVersion            = $dev.OperatingSystemVersion
        JoinType             = $dev.TrustType          # AzureAd / ServerAd (hybrid) / Workplace
        Enabled              = $dev.AccountEnabled
        EntraLastSignIn      = $dev.ApproximateLastSignInDateTime
        EntraRegisteredOwner = $owners -join '; '
        EntraRegisteredUsers = $regUsers -join '; '
        IntuneManaged        = [bool]$intune
        IntunePrimaryUser    = $intune.UserPrincipalName
        IntunePrimaryUserName= $intune.UserDisplayName
        IntuneCompliance     = $intune.ComplianceState
        IntuneLastSync       = $intune.LastSyncDateTime
        SerialNumber         = $intune.SerialNumber
        EntraObjectId        = $dev.Id
        EntraDeviceId        = $dev.DeviceId
    }
}

$results = $results | Sort-Object DeviceName

# --- Output ----------------------------------------------------------------
$results |
    Format-Table DeviceName, OS, JoinType, IntunePrimaryUser, EntraRegisteredOwner, IntuneCompliance -AutoSize

if ($CsvPath) {
    $results | Export-Csv -Path $CsvPath -NoTypeInformation -Encoding UTF8
    Write-Host "Exported to $CsvPath" -ForegroundColor Green
}

# Return objects to the pipeline as well
$results