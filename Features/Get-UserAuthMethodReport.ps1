#Requires -Version 5.1
<#
.SYNOPSIS
    Reports Entra users and their registered authentication methods.

.DESCRIPTION
    Reads users, MFA registration summaries, and per-method details from
    Microsoft Graph. When a Log Analytics workspace ID is supplied, also
    queries AuditLogs for security-info registration events and SigninLogs
    for the last successful sign-in where a non-password factor was performed.

.PARAMETER LogAnalyticsWorkspaceId
    Optional Log Analytics workspace ID. Leave blank to skip Log Analytics.

.PARAMETER RegistrationLookbackDays
    AuditLogs lookback window, from 1 to 730 days.

.PARAMETER SignInLookbackDays
    SigninLogs lookback window, from 1 to 730 days.

.PARAMETER SkipGraphConnect
    Requires an existing Graph connection with the required delegated scopes.

.PARAMETER PassThru
    Retained for consistency with other EntraToolbox features. Rows are always
    returned as objects suitable for pipeline use.

.EXAMPLE
    .\Get-UserAuthMethodReport.ps1

.EXAMPLE
    .\Get-UserAuthMethodReport.ps1 -LogAnalyticsWorkspaceId '00000000-0000-0000-0000-000000000000'
#>
[CmdletBinding()]
param(
    [string]$LogAnalyticsWorkspaceId = '',
    [ValidateRange(1, 730)][int]$RegistrationLookbackDays = 365,
    [ValidateRange(1, 730)][int]$SignInLookbackDays = 90,
    [switch]$SkipGraphConnect,
    [switch]$PassThru
)

$requiredScopes = @('User.Read.All', 'AuditLog.Read.All', 'UserAuthenticationMethod.Read.All')
if ($SkipGraphConnect) {
    $context = Get-MgContext -ErrorAction Stop
    if (-not $context) {
        throw "An existing Graph session with these delegated scopes is required: $($requiredScopes -join ', ')"
    }
    $missingScopes = @($requiredScopes | Where-Object { $_ -notin $context.Scopes })
    if ($missingScopes.Count -gt 0) {
        throw "An existing Graph session with these delegated scopes is required: $($missingScopes -join ', ')"
    }
} else {
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome -ErrorAction Stop | Out-Null
}

$methodFriendlyNames = @{
    microsoftAuthenticatorPush = 'Microsoft Authenticator (Push)'
    microsoftAuthenticatorPasswordless = 'Microsoft Authenticator (Passwordless)'
    passwordlessMicrosoftAuthenticator = 'Microsoft Authenticator (Passwordless)'
    softwareOneTimePasscode = 'Software OTP / Authenticator App (TOTP)'
    hardwareOneTimePasscode = 'Hardware OTP Token'
    mobilePhone = 'Mobile Phone'
    alternateMobilePhone = 'Alternate Mobile Phone'
    officePhone = 'Office Phone'
    sms = 'SMS'
    voice = 'Voice Call'
    voiceMobile = 'Voice Call (Mobile)'
    voiceAlternateMobile = 'Voice Call (Alternate Mobile)'
    voiceOffice = 'Voice Call (Office)'
    push = 'Microsoft Authenticator (Push)'
    oath = 'OATH Code'
    email = 'Email OTP'
    securityQuestion = 'Security Questions'
    appPassword = 'App Password'
    fido2 = 'FIDO2 Security Key'
    passKeyDeviceBound = 'Passkey (Device-bound)'
    passKeyDeviceBoundAuthenticator = 'Passkey (Microsoft Authenticator)'
    passKeyDeviceBoundWindowsHello = 'Passkey (Windows Hello)'
    windowsHelloForBusiness = 'Windows Hello for Business'
    macOsSecureEnclaveKey = 'Platform Credential (macOS)'
    temporaryAccessPass = 'Temporary Access Pass'
    none = 'None'
}

$methodTypeNames = @{
    microsoftAuthenticatorAuthenticationMethod = 'Microsoft Authenticator'
    phoneAuthenticationMethod = 'Phone'
    fido2AuthenticationMethod = 'FIDO2 / Passkey'
    windowsHelloForBusinessAuthenticationMethod = 'Windows Hello for Business'
    softwareOathAuthenticationMethod = 'Software OATH Token'
    hardwareOathAuthenticationMethod = 'Hardware OATH Token'
    emailAuthenticationMethod = 'Email'
    temporaryAccessPassAuthenticationMethod = 'Temporary Access Pass'
    platformCredentialAuthenticationMethod = 'Platform Credential (macOS)'
    externalAuthenticationMethod = 'External MFA'
    qrCodePinAuthenticationMethod = 'QR Code PIN'
}

$datedMethods = [System.Collections.Generic.HashSet[string]]::new([string[]]@(
    'microsoftAuthenticatorPush', 'microsoftAuthenticatorPasswordless', 'passwordlessMicrosoftAuthenticator',
    'fido2', 'passKeyDeviceBound', 'passKeyDeviceBoundAuthenticator', 'passKeyDeviceBoundWindowsHello',
    'windowsHelloForBusiness', 'macOsSecureEnclaveKey', 'temporaryAccessPass'
), [System.StringComparer]::OrdinalIgnoreCase)

function ConvertTo-FriendlyMethod {
    param([string]$Value)
    if ($methodFriendlyNames.ContainsKey($Value)) { return $methodFriendlyNames[$Value] }
    return $Value
}

function Format-DateValue {
    param($Value)
    if ($Value) { return ([datetime]$Value).ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) }
    return ''
}

function Get-GraphPagedCollection {
    param([Parameter(Mandatory)][string]$Uri)

    $items = [System.Collections.Generic.List[object]]::new()
    $nextUri = $Uri
    do {
        $page = Invoke-MgGraphRequest -Method GET -Uri $nextUri -OutputType HashTable -ErrorAction Stop
        foreach ($item in $page.value) { $items.Add($item) }
        $nextUri = $page.'@odata.nextLink'
    } while ($nextUri)
    return $items.ToArray()
}

Write-Host 'Fetching all users from Microsoft Graph...' -ForegroundColor Cyan
$usersUri = 'https://graph.microsoft.com/v1.0/users?$select=id,displayName,userPrincipalName,userType,accountEnabled,createdDateTime,signInActivity&$top=999'
$graphUsers = @(Get-GraphPagedCollection -Uri $usersUri)

Write-Host 'Fetching user registration details...' -ForegroundColor Cyan
$registrationLookup = @{}
$registrationUri = 'https://graph.microsoft.com/beta/reports/authenticationMethods/userRegistrationDetails?$top=999'
foreach ($registration in (Get-GraphPagedCollection -Uri $registrationUri)) {
    if ($registration.id) { $registrationLookup[[string]$registration.id] = $registration }
}
Write-Host "  $($registrationLookup.Count) registration records fetched" -ForegroundColor Gray

$userIds = [System.Collections.Generic.List[string]]::new()
foreach ($user in $graphUsers) {
    $registration = $registrationLookup[[string]$user.id]
    if (-not $registration -or @($registration.methodsRegistered | Where-Object { $datedMethods.Contains($_) }).Count -gt 0) {
        $userIds.Add([string]$user.id)
    }
}

$methodLookup = @{}
$totalUsers = $userIds.Count
$completedUsers = 0
$errorCount = 0
for ($offset = 0; $offset -lt $userIds.Count; $offset += 20) {
    $chunkSize = [Math]::Min(20, $userIds.Count - $offset)
    $pending = [System.Collections.Generic.List[string]]::new()
    foreach ($userId in $userIds.GetRange($offset, $chunkSize)) { $pending.Add($userId) }

    for ($attempt = 1; $pending.Count -gt 0 -and $attempt -le 10; $attempt++) {
        $requests = @($pending | ForEach-Object {
            @{ id = $_; method = 'GET'; url = "/users/$_/authentication/methods" }
        })
        $body = @{ requests = $requests } | ConvertTo-Json -Depth 5
        $batch = Invoke-MgGraphRequest -Method POST -Uri 'https://graph.microsoft.com/v1.0/$batch' `
            -Body $body -ContentType 'application/json' -OutputType HashTable -ErrorAction Stop

        $retryIds = [System.Collections.Generic.List[string]]::new()
        $waitSeconds = 0
        foreach ($response in $batch.responses) {
            $userId = [string]$response.id
            if ($response.status -eq 200) {
                $methodLookup[$userId] = @($response.body.value)
                $completedUsers++
                continue
            }
            if ($response.status -eq 429 -and $attempt -lt 10) {
                $retryIds.Add($userId)
                $retryAfter = 5
                if ($response.headers.'Retry-After') {
                    $parsedRetryAfter = 0
                    if ([int]::TryParse([string]$response.headers.'Retry-After', [ref]$parsedRetryAfter)) {
                        $retryAfter = [Math]::Max(1, $parsedRetryAfter)
                    }
                }
                $waitSeconds = [Math]::Max($waitSeconds, $retryAfter)
                continue
            }
            $methodLookup[$userId] = "Error $($response.status)"
            $completedUsers++
            $errorCount++
        }
        $pending = $retryIds
        if ($waitSeconds -gt 0) { Start-Sleep -Seconds $waitSeconds }
    }

    foreach ($userId in $pending) {
        $methodLookup[$userId] = 'Error 429'
        $completedUsers++
        $errorCount++
    }
    if ($completedUsers -gt 0) {
        Write-Progress -Activity 'Fetching authentication methods' `
            -Status "$completedUsers / $totalUsers users ($errorCount errors)" `
            -PercentComplete ($completedUsers / $totalUsers * 100)
    }
}
Write-Progress -Activity 'Fetching authentication methods' -Completed
if ($errorCount -gt 0) {
    Write-Warning "$errorCount users returned an error when reading authentication methods. Check that your account has an Entra role that can read authentication methods."
}

$registrationEventLookup = @{}
$mfaSignInLookup = @{}
$registrationEventsAvailable = $false
$mfaLookupAvailable = $false
$azContext = $null
$azWamConfigBefore = $null
$workspaceId = $LogAnalyticsWorkspaceId.Trim()

if ([string]::IsNullOrWhiteSpace($workspaceId)) {
    Write-Information 'Log Analytics is disabled because no workspace ID was supplied.' -InformationAction Continue
} else {
    $parsedWorkspaceId = [guid]::Empty
    if (-not [guid]::TryParse($workspaceId, [ref]$parsedWorkspaceId)) {
        throw 'LogAnalyticsWorkspaceId must be a workspace GUID, or blank to skip Log Analytics.'
    }
    if (-not (Get-Command -Name Invoke-AzOperationalInsightsQuery -ErrorAction SilentlyContinue) -or
        -not (Get-Command -Name Connect-AzAccount -ErrorAction SilentlyContinue)) {
        Write-Warning 'Az.Accounts and Az.OperationalInsights are required for Log Analytics. Log Analytics columns will show N/A.'
    } else {
        try {
            $graphTenantId = (Get-MgContext -ErrorAction Stop).TenantId
            $azContext = Get-AzContext -ErrorAction Stop
            $azSignInNeeded = -not $azContext -or ($graphTenantId -and $azContext.Tenant.Id -ne $graphTenantId)
            if (-not $azSignInNeeded) {
                try {
                    $null = Get-AzAccessToken -ResourceTypeName OperationalInsights -ErrorAction Stop -WarningAction SilentlyContinue
                } catch {
                    Write-Host "Cached Azure sign-in ($($azContext.Account.Id)) cannot get a Log Analytics token silently; signing in again..." -ForegroundColor Cyan
                    $azSignInNeeded = $true
                }
            }
            if ($azSignInNeeded) {
                Write-Host "Connecting Azure PowerShell to tenant $graphTenantId..." -ForegroundColor Cyan
                if (Get-Command -Name Get-AzConfig -ErrorAction SilentlyContinue) {
                    $azWamConfigBefore = Get-AzConfig -EnableLoginByWam -WarningAction SilentlyContinue
                }
                $azConnectParams = @{ ErrorAction = 'Stop'; AuthScope = 'OperationalInsightsEndpointResourceId' }
                if ($graphTenantId) { $azConnectParams.Tenant = $graphTenantId }
                if ($azContext -and $azContext.Subscription -and (-not $graphTenantId -or $azContext.Tenant.Id -eq $graphTenantId)) {
                    $azConnectParams.Subscription = $azContext.Subscription.Id
                }
                try {
                    Connect-AzAccount @azConnectParams | Out-Null
                } catch {
                    Write-Warning "Interactive Azure sign-in failed: $($_.Exception.Message) Falling back to device code sign-in..."
                    $azConnectParams.UseDeviceAuthentication = $true
                    Connect-AzAccount @azConnectParams | Out-Null
                }
                $azContext = Get-AzContext -ErrorAction Stop
                $null = Get-AzAccessToken -ResourceTypeName OperationalInsights -ErrorAction Stop -WarningAction SilentlyContinue
            }
            if (-not $azContext) { throw 'Azure sign-in did not produce an active context.' }
            Write-Host "  Azure account: $($azContext.Account.Id); tenant: $($azContext.Tenant.Id)" -ForegroundColor Gray
        } catch {
            $azContext = $null
            Write-Warning "Could not sign in to Azure. Log Analytics columns will show N/A. Error: $_"
        }

        if ($azContext) {
            $registrationQuery = @"
AuditLogs
| where TimeGenerated >= ago($($RegistrationLookbackDays)d)
| where LoggedByService == "Authentication Methods"
| where OperationName contains "registered security info"
| where Result == "success"
| extend UserId = tostring(TargetResources[0].id)
| where isnotempty(UserId)
| summarize FirstRegistration = min(TimeGenerated), arg_max(TimeGenerated, ResultReason) by UserId
"@
            try {
                $queryResult = Invoke-AzOperationalInsightsQuery -WorkspaceId $parsedWorkspaceId.ToString() `
                    -Query $registrationQuery -Wait 600 -ErrorAction Stop
                foreach ($row in $queryResult.Results) {
                    $registrationEventLookup[[string]$row.UserId.ToLowerInvariant()] = @{
                        First = Format-DateValue $row.FirstRegistration
                        Last = Format-DateValue $row.TimeGenerated
                        Detail = $row.ResultReason
                    }
                }
                $registrationEventsAvailable = $true
            } catch {
                Write-Warning "AuditLogs query failed for workspace '$workspaceId' (account '$($azContext.Account.Id)'). Error: $_"
            }

            $mfaQuery = @"
SigninLogs
| where TimeGenerated >= ago($($SignInLookbackDays)d)
| where ResultType == "0"
| project TimeGenerated, UserId, AuthenticationDetails
| mv-expand AuthStep = todynamic(AuthenticationDetails)
| extend Method = tostring(AuthStep.authenticationMethod), Succeeded = tobool(AuthStep.succeeded)
| where Succeeded and isnotempty(Method) and Method !in ("Password", "Previously satisfied")
| summarize arg_max(TimeGenerated, Method) by UserId
"@
            try {
                $queryResult = Invoke-AzOperationalInsightsQuery -WorkspaceId $parsedWorkspaceId.ToString() `
                    -Query $mfaQuery -Wait 600 -ErrorAction Stop
                foreach ($row in $queryResult.Results) {
                    if ($row.UserId) {
                        $mfaSignInLookup[[string]$row.UserId.ToLowerInvariant()] = @{
                            Time = Format-DateValue $row.TimeGenerated
                            Method = $row.Method
                        }
                    }
                }
                $mfaLookupAvailable = $true
            } catch {
                Write-Warning "SigninLogs query failed for workspace '$workspaceId' (account '$($azContext.Account.Id)'). Error: $_"
            }
        }
    }
}

if ($azWamConfigBefore -and (Get-Command -Name Get-AzConfig -ErrorAction SilentlyContinue)) {
    try {
        $azWamConfigNow = Get-AzConfig -EnableLoginByWam -WarningAction SilentlyContinue
        if ($azWamConfigNow.Value -ne $azWamConfigBefore.Value) {
            if ($azWamConfigBefore.Scope -eq 'Default') {
                Clear-AzConfig -EnableLoginByWam -Scope CurrentUser | Out-Null
            } else {
                Update-AzConfig -EnableLoginByWam $azWamConfigBefore.Value -Scope CurrentUser | Out-Null
            }
        }
    } catch {
        Write-Warning "Could not restore the Azure PowerShell EnableLoginByWam setting. Error: $_"
    }
}

$results = [System.Collections.Generic.List[object]]::new()
foreach ($user in $graphUsers) {
    $userId = ([string]$user.id).ToLowerInvariant()
    $registration = $registrationLookup[[string]$user.id]
    $methods = $methodLookup[[string]$user.id]
    $methodEntries = [System.Collections.Generic.List[string]]::new()
    $methodDates = [System.Collections.Generic.List[datetime]]::new()

    if (-not $methodLookup.ContainsKey([string]$user.id)) {
        if ($registration -and $registration.methodsRegistered) {
            foreach ($registeredMethod in $registration.methodsRegistered) {
                $methodEntries.Add("$(ConvertTo-FriendlyMethod $registeredMethod) [date unknown]")
            }
        }
    } elseif ($methods -is [string]) {
        $methodEntries.Add($methods)
    } else {
        foreach ($method in $methods) {
            $type = ([string]$method.'@odata.type') -replace '^#microsoft\.graph\.', ''
            if ($type -eq 'passwordAuthenticationMethod') { continue }
            $name = if ($methodTypeNames.ContainsKey($type)) { $methodTypeNames[$type] } else { $type }
            $label = if ($method.displayName) { "$name - $($method.displayName)" }
                elseif ($method.phoneType) { "$name ($($method.phoneType))" }
                else { $name }
            if ($method.createdDateTime) {
                $created = [datetime]$method.createdDateTime
                $methodDates.Add($created)
                $methodEntries.Add("$label [$($created.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture))]")
            } else {
                $methodEntries.Add("$label [date unknown]")
            }
        }
    }
    $sortedDates = @($methodDates | Sort-Object)
    $registeredMethods = if ($registration -and $registration.methodsRegistered -and $registration.methodsRegistered.Count -gt 0) {
        ($registration.methodsRegistered | ForEach-Object { ConvertTo-FriendlyMethod $_ }) -join ' | '
    } else { 'None' }
    $systemPreferred = if ($registration -and $registration.systemPreferredAuthenticationMethods) {
        ($registration.systemPreferredAuthenticationMethods | ForEach-Object { ConvertTo-FriendlyMethod $_ }) -join ' | '
    } else { '' }
    $registrationEvent = $registrationEventLookup[$userId]
    $mfaSignIn = $mfaSignInLookup[$userId]
    $mfaColumn = "2FA Sign-In (Last $SignInLookbackDays Days)"
    $hasMfaSignIn = if ($mfaLookupAvailable) { if ($mfaSignIn) { 'Yes' } else { 'No' } } else { 'N/A' }

    $results.Add([PSCustomObject][ordered]@{
        'Display Name' = $user.displayName
        'User Principal Name' = $user.userPrincipalName
        'User Type' = $user.userType
        'Account Enabled' = if ($user.accountEnabled) { 'Yes' } else { 'No' }
        'Account Created' = Format-DateValue $user.createdDateTime
        'MFA Registered' = if ($registration) { $registration.isMfaRegistered } else { 'N/A' }
        'MFA Capable' = if ($registration) { $registration.isMfaCapable } else { 'N/A' }
        'Passwordless Capable' = if ($registration) { $registration.isPasswordlessCapable } else { 'N/A' }
        'SSPR Registered' = if ($registration) { $registration.isSsprRegistered } else { 'N/A' }
        'Default MFA Method' = if ($registration -and $registration.defaultMfaMethod) { ConvertTo-FriendlyMethod $registration.defaultMfaMethod } else { '' }
        'Preferred MFA Method' = if ($registration -and $registration.userPreferredMethodForSecondaryAuthentication) { ConvertTo-FriendlyMethod $registration.userPreferredMethodForSecondaryAuthentication } else { '' }
        'System Preferred MFA Enabled' = if ($registration) { $registration.isSystemPreferredAuthenticationMethodEnabled } else { 'N/A' }
        'System Preferred MFA Method' = $systemPreferred
        'Registered Authentication Methods' = $registeredMethods
        'Authentication Method Details [Registered]' = if ($methodEntries.Count -gt 0) { $methodEntries -join ' | ' } else { 'None' }
        'Earliest Method Registered' = if ($sortedDates.Count -gt 0) { $sortedDates[0].ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) } else { '' }
        'Latest Method Registered' = if ($sortedDates.Count -gt 0) { $sortedDates[-1].ToString('yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture) } else { '' }
        'First Security Info Registration (Audit Log)' = if ($registrationEvent) { $registrationEvent.First } elseif ($registrationEventsAvailable) { '' } else { 'N/A' }
        'Last Security Info Registration (Audit Log)' = if ($registrationEvent) { $registrationEvent.Last } elseif ($registrationEventsAvailable) { '' } else { 'N/A' }
        'Last Security Info Registration Detail' = if ($registrationEvent) { $registrationEvent.Detail } else { '' }
        'Last Successful Sign-In' = if ($user.signInActivity) { Format-DateValue $user.signInActivity.lastSuccessfulSignInDateTime } else { '' }
        $mfaColumn = $hasMfaSignIn
        'Last 2FA Sign-In' = if ($mfaSignIn) { $mfaSignIn.Time } else { '' }
        'Last 2FA Method' = if ($mfaSignIn) { $mfaSignIn.Method } else { '' }
    })
}

foreach ($result in $results) { Write-Output $result }
