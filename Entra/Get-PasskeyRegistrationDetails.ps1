<#
.SYNOPSIS
    Reports passkey / Windows Hello for Business registration for interactive (employee) accounts in Entra ID.

.DESCRIPTION
    1. Pulls in-scope users (employeeType = 'Permanent' OR employeeId populated - pick with -ScopeBy).
    2. Pulls the Authentication Methods registration report (userRegistrationDetails) in one paged call.
    3. Joins the two and splits users into:
         - Windows Hello for Business           (windowsHelloForBusiness)
         - Microsoft Authenticator passkey      (passKeyDeviceBoundAuthenticator)
         - Windows Hello passkey (non-WHfB)     (passKeyDeviceBoundWindowsHello)
         - Other device-bound passkey           (passKeyDeviceBound  - typically FIDO2 security keys)
         - Synced passkey                       (passKeySynced)
    4. Optional -IncludeFido2Detail: for users with any FIDO2 passkey, pulls each key's model + AAGUID.

    Required Graph permissions: User.Read.All, AuditLog.Read.All
    (+ UserAuthenticationMethod.Read.All if using -IncludeFido2Detail). Report needs Entra ID P1/P2.

.EXAMPLE
    .\Get-PasskeyRegistrationStats.ps1 -ScopeBy EmployeeType -IncludeFido2Detail
#>
[CmdletBinding()]
param(
    [ValidateSet('EmployeeType', 'EmployeeId')]
    [string]$ScopeBy = 'EmployeeType',

    [string]$EmployeeTypeValue = 'Permanent',

    [switch]$IncludeFido2Detail,

    [string]$OutputFolder = '.'
)

$scopes = @('User.Read.All', 'AuditLog.Read.All')
if ($IncludeFido2Detail) { $scopes += 'UserAuthenticationMethod.Read.All' }
Connect-MgGraph -Scopes $scopes -NoWelcome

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

# --- 1. In-scope users (advanced query needed for employeeId/employeeType filters) -----------------
$filter = switch ($ScopeBy) {
    'EmployeeType' { "accountEnabled eq true and employeeType eq '$EmployeeTypeValue'" }
    'EmployeeId'   { "accountEnabled eq true and employeeId ne null" }
}
$select = 'id,displayName,userPrincipalName,employeeId,employeeType,department'
$usersUri = "https://graph.microsoft.com/v1.0/users?`$filter=$filter&`$select=$select&`$count=true&`$top=999"

Write-Host "Fetching users ($ScopeBy)..." -ForegroundColor Cyan
$users = Invoke-GraphPaged -Uri $usersUri -Headers @{ ConsistencyLevel = 'eventual' }
Write-Host "  $($users.Count) in-scope users"

# --- 2. Registration report (beta exposes the newer passkey enum values reliably) --------------------
Write-Host "Fetching registration details..." -ForegroundColor Cyan
$regUri = 'https://graph.microsoft.com/beta/reports/authenticationMethods/userRegistrationDetails?$top=999'
$reg = Invoke-GraphPaged -Uri $regUri -Headers @{ Prefer = 'include-unknown-enum-members' }

$regById = @{}
foreach ($r in $reg) { $regById[$r.id] = $r }

# --- 3. Join + categorise ---------------------------------------------------------------------------
$report = foreach ($u in $users) {
    $m = @($regById[$u.id].methodsRegistered)

    $whfb    = $m -contains 'windowsHelloForBusiness'
    $authPk  = $m -contains 'passKeyDeviceBoundAuthenticator'
    $winPk   = $m -contains 'passKeyDeviceBoundWindowsHello'
    $otherPk = ($m -contains 'passKeyDeviceBound') -or ($m -contains 'fido2SecurityKey')
    $syncPk  = $m -contains 'passKeySynced'

    [pscustomobject]@{
        UserPrincipalName        = $u.userPrincipalName
        DisplayName              = $u.displayName
        EmployeeId               = $u.employeeId
        EmployeeType             = $u.employeeType
        Department               = $u.department
        WindowsHelloForBusiness  = $whfb
        AuthenticatorPasskey     = $authPk
        WindowsHelloPasskey      = $winPk
        OtherDeviceBoundPasskey  = $otherPk
        SyncedPasskey            = $syncPk
        AnyFido2Passkey          = $authPk -or $winPk -or $otherPk -or $syncPk
        AnyPhishResistant        = $whfb -or $authPk -or $winPk -or $otherPk -or $syncPk
        InReport                 = $regById.ContainsKey($u.id)
        MethodsRegistered        = ($m -join ';')
        UserId                   = $u.id
    }
}

# --- 4. Optional: per-key detail (model / AAGUID) for anyone with a FIDO2 passkey -------------------
if ($IncludeFido2Detail) {
    $pkUsers = $report | Where-Object AnyFido2Passkey
    Write-Host "Fetching FIDO2 key detail for $($pkUsers.Count) users..." -ForegroundColor Cyan
    $keyDetail = foreach ($u in $pkUsers) {
        $keys = Invoke-GraphPaged -Uri "https://graph.microsoft.com/beta/users/$($u.UserId)/authentication/fido2Methods"
        foreach ($k in $keys) {
            [pscustomobject]@{
                UserPrincipalName = $u.UserPrincipalName
                DisplayName       = $k.displayName
                Model             = $k.model
                AaGuid            = $k.aaGuid
                PasskeyType       = $k.passkeyType   # beta; may be empty depending on tenant/rollout
                CreatedDateTime   = $k.createdDateTime
            }
        }
    }
    $keyDetail | Export-Csv (Join-Path $OutputFolder 'Passkey-KeyDetail.csv') -NoTypeInformation -Encoding UTF8
}

# --- 5. Output --------------------------------------------------------------------------------------
$stamp = Get-Date -Format 'yyyyMMdd-HHmm'
$report | Export-Csv (Join-Path $OutputFolder "Passkey-Registration-$stamp.csv") -NoTypeInformation -Encoding UTF8

$total = $report.Count
function Pct($n) { if ($total) { '{0:P1}' -f ($n / $total) } else { 'n/a' } }
$summary = @(
    'WindowsHelloForBusiness', 'AuthenticatorPasskey', 'WindowsHelloPasskey',
    'OtherDeviceBoundPasskey', 'SyncedPasskey', 'AnyFido2Passkey', 'AnyPhishResistant'
) | ForEach-Object {
    $n = ($report | Where-Object $_).Count
    [pscustomobject]@{ Category = $_; Users = $n; PercentOfInScope = Pct $n }
}
$summary += [pscustomobject]@{ Category = 'NotInReport'; Users = ($report | Where-Object { -not $_.InReport }).Count; PercentOfInScope = '' }

Write-Host "`nIn-scope users: $total" -ForegroundColor Green
$summary | Format-Table -AutoSize
$summary | Export-Csv (Join-Path $OutputFolder "Passkey-Summary-$stamp.csv") -NoTypeInformation -Encoding UTF8

# --- 6. Per-department views ------------------------------------------------------------------------
function Get-DepartmentView {
    param([object[]]$Rows, [string]$Flag, [string]$Label)
    $Rows |
        Group-Object { if ([string]::IsNullOrWhiteSpace($_.Department)) { '(No department)' } else { $_.Department.Trim() } } |
        ForEach-Object {
            $deptTotal = $_.Count
            $n = @($_.Group | Where-Object $Flag).Count
            [pscustomobject]@{
                Department       = $_.Name
                TotalUsers       = $deptTotal
                $Label           = $n
                NotRegistered    = $deptTotal - $n
                PercentRegistered = [math]::Round(($n / $deptTotal) * 100, 1)
            }
        } |
        Sort-Object Department
}

$deptPhishResistant = Get-DepartmentView -Rows $report -Flag 'AnyPhishResistant'    -Label 'PhishResistantUsers'
$deptAuthenticator  = Get-DepartmentView -Rows $report -Flag 'AuthenticatorPasskey' -Label 'AuthenticatorPasskeyUsers'

Write-Host "`nBy department - any phishing-resistant method" -ForegroundColor Green
$deptPhishResistant | Format-Table -AutoSize
Write-Host "By department - Microsoft Authenticator passkey" -ForegroundColor Green
$deptAuthenticator | Format-Table -AutoSize

$deptPhishResistant | Export-Csv (Join-Path $OutputFolder "Passkey-Dept-PhishResistant-$stamp.csv") -NoTypeInformation -Encoding UTF8
$deptAuthenticator  | Export-Csv (Join-Path $OutputFolder "Passkey-Dept-Authenticator-$stamp.csv")  -NoTypeInformation -Encoding UTF8