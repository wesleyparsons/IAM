<#
.SYNOPSIS
    Reports passkey / Windows Hello for Business / macOS Platform SSO registration for interactive (employee) accounts in Entra ID,
    with optional separate reporting for admin accounts.

.DESCRIPTION
    1. Pulls in-scope users (employeeType = 'Permanent' OR employeeId populated - pick with -ScopeBy).
       Accounts whose UPN starts with an admin prefix ('a-' or 'ca-' by default) are always excluded from this population.
    2. Optional -IncludeAdminAccounts: separately pulls enabled accounts whose UPN starts with any admin prefix
       (no employee filter applied) and reports on them in their own files.
    3. Pulls the Authentication Methods registration report (userRegistrationDetails) once and joins it to both populations.
    4. Splits users into:
         - Windows Hello for Business           (windowsHelloForBusiness)
         - macOS Platform SSO (Secure Enclave)  (macOSSecureEnclaveKey)
         - Microsoft Authenticator passkey      (passKeyDeviceBoundAuthenticator)
         - Windows Hello passkey (non-WHfB)     (passKeyDeviceBoundWindowsHello)
         - Other device-bound passkey           (passKeyDeviceBound  - typically FIDO2 security keys)
         - Synced passkey                       (passKeySynced)
    5. Produces, per population: per-user CSV, summary CSV, and two department views
       (any phishing-resistant method / Authenticator passkey).
    6. Optional -IncludeFido2Detail: for users with any FIDO2 passkey, pulls each key's model + AAGUID.

    Required Graph permissions: User.Read.All, AuditLog.Read.All
    (+ UserAuthenticationMethod.Read.All if using -IncludeFido2Detail). Report needs Entra ID P1/P2.

.EXAMPLE
    .\Get-PasskeyRegistrationStats.ps1 -ScopeBy EmployeeId -IncludeAdminAccounts -OutputFolder 'C:\Reports\Passkeys'
#>
[CmdletBinding()]
param(
    [ValidateSet('EmployeeType', 'EmployeeId')]
    [string]$ScopeBy = 'EmployeeType',

    [string]$EmployeeTypeValue = 'Permanent',

    [switch]$IncludeAdminAccounts,

    [string[]]$AdminUpnPrefix = @('a-', 'ca-'),

    [switch]$IncludeFido2Detail,

    [string]$OutputFolder = '.'
)

$scopes = @('User.Read.All', 'AuditLog.Read.All')
if ($IncludeFido2Detail) { $scopes += 'UserAuthenticationMethod.Read.All' }
Connect-MgGraph -Scopes $scopes -NoWelcome

if (-not (Test-Path $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder | Out-Null }
$stamp  = Get-Date -Format 'yyyyMMdd-HHmm'
$select = 'id,displayName,userPrincipalName,employeeId,employeeType,department'

#region Helpers
function Invoke-GraphPaged {
    param([string]$Uri, [hashtable]$Headers = @{})
    $all = [System.Collections.Generic.List[object]]::new()
    while ($Uri) {
        $resp = Invoke-MgGraphRequest -Method GET -Uri $Uri -Headers $Headers -OutputType PSObject
        foreach ($item in $resp.value) { $all.Add($item) }
        $Uri = $resp.'@odata.nextLink'
    }
    $all
}

function ConvertTo-PasskeyRow {
    param($User, [hashtable]$RegById, [string]$AccountType)
    $r = $RegById[$User.id]
    $m = @($r.methodsRegistered)

    $whfb    = $m -contains 'windowsHelloForBusiness'
    $macPsso = $m -contains 'macOSSecureEnclaveKey'
    $authPk  = $m -contains 'passKeyDeviceBoundAuthenticator'
    $winPk   = $m -contains 'passKeyDeviceBoundWindowsHello'
    $otherPk = ($m -contains 'passKeyDeviceBound') -or ($m -contains 'fido2SecurityKey')
    $syncPk  = $m -contains 'passKeySynced'

    [pscustomobject]@{
        AccountType             = $AccountType
        UserPrincipalName       = $User.userPrincipalName
        DisplayName             = $User.displayName
        EmployeeId              = $User.employeeId
        EmployeeType            = $User.employeeType
        Department              = $User.department
        HoldsAdminRole          = [bool]$r.isAdmin
        WindowsHelloForBusiness = $whfb
        MacPlatformSso          = $macPsso
        AuthenticatorPasskey    = $authPk
        WindowsHelloPasskey     = $winPk
        OtherDeviceBoundPasskey = $otherPk
        SyncedPasskey           = $syncPk
        AnyFido2Passkey         = $authPk -or $winPk -or $otherPk -or $syncPk
        AnyPhishResistant       = $whfb -or $macPsso -or $authPk -or $winPk -or $otherPk -or $syncPk
        InReport                = $null -ne $r
        MethodsRegistered       = ($m -join ';')
        UserId                  = $User.id
    }
}

function Get-DepartmentView {
    param([object[]]$Rows, [string]$Flag, [string]$Label)
    $Rows |
        Group-Object { if ([string]::IsNullOrWhiteSpace($_.Department)) { '(No department)' } else { $_.Department.Trim() } } |
        ForEach-Object {
            $deptTotal = $_.Count
            $n = @($_.Group | Where-Object $Flag).Count
            [pscustomobject]@{
                Department        = $_.Name
                TotalUsers        = $deptTotal
                $Label            = $n
                NotRegistered     = $deptTotal - $n
                PercentRegistered = [math]::Round(($n / $deptTotal) * 100, 1)
            }
        } |
        Sort-Object Department
}

function Export-PasskeyReports {
    param([object[]]$Rows, [string]$Prefix, [string]$Title)

    $total = $Rows.Count
    Write-Host "`n===== $Title - $total accounts =====" -ForegroundColor Green
    if (-not $total) { Write-Host '  No accounts in scope.'; return }

    $Rows | Export-Csv (Join-Path $OutputFolder "$Prefix-Registration-$stamp.csv") -NoTypeInformation -Encoding UTF8

    $summary = @(
        'WindowsHelloForBusiness', 'MacPlatformSso', 'AuthenticatorPasskey', 'WindowsHelloPasskey',
        'OtherDeviceBoundPasskey', 'SyncedPasskey', 'AnyFido2Passkey', 'AnyPhishResistant'
    ) | ForEach-Object {
        $n = @($Rows | Where-Object $_).Count
        [pscustomobject]@{ Category = $_; Users = $n; PercentOfInScope = [math]::Round(($n / $total) * 100, 1) }
    }
    $summary += [pscustomobject]@{ Category = 'NotInReport'; Users = @($Rows | Where-Object { -not $_.InReport }).Count; PercentOfInScope = $null }

    $summary | Format-Table -AutoSize
    $summary | Export-Csv (Join-Path $OutputFolder "$Prefix-Summary-$stamp.csv") -NoTypeInformation -Encoding UTF8

    $deptPR   = Get-DepartmentView -Rows $Rows -Flag 'AnyPhishResistant'    -Label 'PhishResistantUsers'
    $deptAuth = Get-DepartmentView -Rows $Rows -Flag 'AuthenticatorPasskey' -Label 'AuthenticatorPasskeyUsers'

    Write-Host "By department - any phishing-resistant method" -ForegroundColor Cyan
    $deptPR | Format-Table -AutoSize
    Write-Host "By department - Microsoft Authenticator passkey" -ForegroundColor Cyan
    $deptAuth | Format-Table -AutoSize

    $deptPR   | Export-Csv (Join-Path $OutputFolder "$Prefix-Dept-PhishResistant-$stamp.csv") -NoTypeInformation -Encoding UTF8
    $deptAuth | Export-Csv (Join-Path $OutputFolder "$Prefix-Dept-Authenticator-$stamp.csv")  -NoTypeInformation -Encoding UTF8
}
#endregion

# --- 1. Standard users (advanced query needed for employeeId/employeeType filters) -----------------
$filter = switch ($ScopeBy) {
    'EmployeeType' { "accountEnabled eq true and employeeType eq '$EmployeeTypeValue'" }
    'EmployeeId'   { "accountEnabled eq true and employeeId ne null" }
}
$usersUri = "https://graph.microsoft.com/v1.0/users?`$filter=$filter&`$select=$select&`$count=true&`$top=999"

Write-Host "Fetching standard users ($ScopeBy)..." -ForegroundColor Cyan
function Test-AdminUpn {
    param([string]$Upn)
    foreach ($p in $AdminUpnPrefix) {
        if ($Upn.StartsWith($p, [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    $false
}

$users = Invoke-GraphPaged -Uri $usersUri -Headers @{ ConsistencyLevel = 'eventual' } |
    Where-Object { -not (Test-AdminUpn $_.userPrincipalName) }
Write-Host "  $(@($users).Count) standard users (admin-prefixed accounts excluded)"

# --- 2. Admin accounts (UPN prefix, no employee filter) ---------------------------------------------
$admins = @()
if ($IncludeAdminAccounts) {
    $prefixClause = ($AdminUpnPrefix | ForEach-Object { "startsWith(userPrincipalName,'$_')" }) -join ' or '
    $adminFilter = "accountEnabled eq true and ($prefixClause)"
    $adminUri = "https://graph.microsoft.com/v1.0/users?`$filter=$adminFilter&`$select=$select&`$count=true&`$top=999"
    Write-Host "Fetching admin accounts (UPN starts with $($AdminUpnPrefix -join ' / '))..." -ForegroundColor Cyan
    $admins = Invoke-GraphPaged -Uri $adminUri -Headers @{ ConsistencyLevel = 'eventual' }
    Write-Host "  $(@($admins).Count) admin accounts"
}

# --- 3. Registration report (beta exposes the newer passkey enum values reliably) --------------------
Write-Host "Fetching registration details..." -ForegroundColor Cyan
$regUri = 'https://graph.microsoft.com/beta/reports/authenticationMethods/userRegistrationDetails?$top=999'
$reg = Invoke-GraphPaged -Uri $regUri -Headers @{ Prefer = 'include-unknown-enum-members' }
$regById = @{}
foreach ($r in $reg) { $regById[$r.id] = $r }

# --- 4. Join + categorise ---------------------------------------------------------------------------
$userRows  = @(foreach ($u in $users)  { ConvertTo-PasskeyRow -User $u -RegById $regById -AccountType 'Standard' })
$adminRows = @(foreach ($u in $admins) { ConvertTo-PasskeyRow -User $u -RegById $regById -AccountType 'Admin' })

# --- 5. Reports (separate files per population) -----------------------------------------------------
Export-PasskeyReports -Rows $userRows -Prefix 'Passkey-Users' -Title 'Standard users'
if ($IncludeAdminAccounts) {
    Export-PasskeyReports -Rows $adminRows -Prefix 'Passkey-Admins' -Title 'Admin accounts'
}

# --- 6. Optional: per-key detail (model / AAGUID) for anyone with a FIDO2 passkey -------------------
if ($IncludeFido2Detail) {
    $pkRows = @($userRows + $adminRows) | Where-Object AnyFido2Passkey
    Write-Host "`nFetching FIDO2 key detail for $(@($pkRows).Count) accounts..." -ForegroundColor Cyan
    $keyDetail = foreach ($u in $pkRows) {
        $keys = Invoke-GraphPaged -Uri "https://graph.microsoft.com/beta/users/$($u.UserId)/authentication/fido2Methods"
        foreach ($k in $keys) {
            [pscustomobject]@{
                AccountType       = $u.AccountType
                UserPrincipalName = $u.UserPrincipalName
                DisplayName       = $k.displayName
                Model             = $k.model
                AaGuid            = $k.aaGuid
                PasskeyType       = $k.passkeyType   # beta; may be empty depending on tenant/rollout
                CreatedDateTime   = $k.createdDateTime
            }
        }
    }
    $keyDetail | Where-Object AccountType -eq 'Standard' |
        Export-Csv (Join-Path $OutputFolder "Passkey-Users-KeyDetail-$stamp.csv") -NoTypeInformation -Encoding UTF8
    if ($IncludeAdminAccounts) {
        $keyDetail | Where-Object AccountType -eq 'Admin' |
            Export-Csv (Join-Path $OutputFolder "Passkey-Admins-KeyDetail-$stamp.csv") -NoTypeInformation -Encoding UTF8
    }
}

Write-Host "`nReports written to $((Resolve-Path $OutputFolder).Path)" -ForegroundColor Green