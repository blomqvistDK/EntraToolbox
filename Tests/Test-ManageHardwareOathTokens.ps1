#Requires -Version 5.1
$ErrorActionPreference = 'Stop'
$feature = Join-Path (Split-Path $PSScriptRoot -Parent) 'Features\Manage-HardwareOathTokens.ps1'
Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
$globalEnvironment = Get-MgEnvironment -Name Global
$graphSession = [Microsoft.Graph.PowerShell.Authentication.GraphSession]::Instance
$originalEnvironment = $graphSession.Environment
$graphSession.Environment = $globalEnvironment
function Assert-TokenManagement([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw "FAIL: $Message" }
    Write-Host "PASS: $Message"
}
$global:TokenManagementTest = @{
    Tenant='tenant-a'; Retry=3; Requests=0; Posts=0; Deletes=0; Reject=$false; Unknown=$false; FailRestore=$false; DeleteScope=$true; Connects=0
    NextUri='https://graph.microsoft.com/beta/directory/authenticationMethodDevices/hardwareOathDevices?page=2'
    Token=[pscustomobject]@{
        id='11111111-1111-1111-1111-111111111111'; serialNumber='0001'; status='available'
        assignedTo=$null; manufacturer='Vendor'; model='Model'; displayName='Token'
        timeIntervalInSeconds=30; hashFunction='hmacsha1'; lastUsedDateTime=$null; secretKey='SYNTHETICSECRET'
    }
}
function Get-MgContext {
    $scopes = @('Policy.Read.All','UserAuthenticationMethod.ReadWrite.All')
    if ($global:TokenManagementTest.DeleteScope) { $scopes += 'Policy.ReadWrite.AuthenticationMethod' }
    [pscustomobject]@{ TenantId=$global:TokenManagementTest.Tenant; Scopes=$scopes }
}
function Connect-MgGraph {
    [CmdletBinding()]param($Scopes,$NoWelcome,$ContextScope,$TenantId)
    if ($TenantId -ne 'tenant-a' -or 'Policy.ReadWrite.AuthenticationMethod' -notin $Scopes) { throw 'Unexpected connection request' }
    $global:TokenManagementTest.DeleteScope = $true
    $global:TokenManagementTest.Connects++
}
function Get-MgRequestContext { [pscustomobject]@{ MaxRetry=$global:TokenManagementTest.Retry } }
function Set-MgRequestContext {
    [CmdletBinding(SupportsShouldProcess)]param([int]$MaxRetry)
    if ($MaxRetry -eq 3 -and $global:TokenManagementTest.FailRestore) { throw 'Synthetic restore failure' }
    $global:TokenManagementTest.Retry = $MaxRetry
}
function Invoke-MgGraphRequest {
    [CmdletBinding()]param($Method,$Uri,$OutputType,$Body,$ContentType)
    $state = $global:TokenManagementTest
    $state.Requests++
    if ($Method -eq 'DELETE') {
        $state.Deletes++
        Assert-TokenManagement ($state.Retry -eq 0 -and $Uri -eq '/beta/directory/authenticationMethodDevices/hardwareOathDevices/11111111-1111-1111-1111-111111111111' -and -not $Body) 'Deletion uses the selected token and disables retries'
        if ($state.Unknown) { throw 'Synthetic network error' }
        if ($state.Reject) {
            $exception = [Exception]::new('Synthetic Graph error')
            $exception | Add-Member -NotePropertyName ResponseStatusCode -NotePropertyValue 403
            throw $exception
        }
        return
    }
    if ($Method -eq 'POST') {
        $state.Posts++
        Assert-TokenManagement ($state.Retry -eq 0 -and $ContentType -eq 'application/json' -and
            $Uri -eq '/beta/users/user%40example.test/authentication/hardwareOathMethods' -and
            ($Body | ConvertFrom-Json).device.id -eq $state.Token.id) 'Assignment uses the selected token and user with retries disabled'
        if ($state.Unknown) { throw 'Synthetic network error' }
        if ($state.Reject) {
            $exception = [Exception]::new('Synthetic Graph error')
            $exception | Add-Member -NotePropertyName ResponseStatusCode -NotePropertyValue 403
            throw $exception
        }
        if ([uri]::new($Uri, [UriKind]::RelativeOrAbsolute).IsAbsoluteUri) { throw 'Inventory requests must not change the Graph SDK environment.' }
        return [pscustomobject]@{ id=$state.Token.id }
    }
    if ($Uri -like '*hardwareOathDevices/11111111-1111-1111-1111-111111111111') { return $state.Token }
    if ($Uri -like '*page=2*') {
        if ($Uri -ne '/beta/directory/authenticationMethodDevices/hardwareOathDevices?page=2&token=a%2Fb%2B%3D') { throw 'Continuation query was changed.' }
        return [pscustomobject]@{ value=@([pscustomobject]@{ device=[pscustomobject]@{
            id='22222222-2222-2222-2222-222222222222'; serialNumber='0002'; status='assigned'
            assignedTo=[pscustomobject]@{ id='user-id'; displayName='Example User' }
        } }) }
    }
    return [pscustomobject]@{ value=@($state.Token); '@odata.nextLink'=$state.NextUri }
}
try {
    $global:TokenManagementTest.NextUri = 'https://graph.microsoft.com/beta/directory/authenticationMethodDevices/hardwareOathDevices?page=2&token=a%2Fb%2B%3D'
    $rows = @(& $feature -Action List -SkipGraphConnect)
    Assert-TokenManagement ($rows.Count -eq 2 -and $rows[0].SerialNumber -eq '0001' -and -not $rows[0].IsAssigned -and $rows[1].IsAssigned -and $rows[1].AssignedTo -eq 'Example User' -and $rows[1].Status -eq 'assigned') 'Inventory preserves encoded pagination and includes available and assigned tokens'
    Assert-TokenManagement (($rows | Out-String) -notmatch 'SYNTHETICSECRET' -and -not $rows[0].PSObject.Properties['secretKey']) 'Inventory never outputs token secrets'
    $brokenEnvironment = [Activator]::CreateInstance($globalEnvironment.GetType())
    $brokenEnvironment.GraphEndpoint = 'https://graph.microsoft.com'
    $graphSession.Environment = $brokenEnvironment
    $before = $global:TokenManagementTest.Requests
    $blocked = $false
    try { $null = @(& $feature -Action List -SkipGraphConnect) } catch { $blocked = $_.Exception.Message -like '*Sign out and sign in again*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Requests -eq $before) 'Inventory reports a broken Graph authentication environment before making a request'
    $graphSession.Environment = $globalEnvironment
    $global:TokenManagementTest.NextUri = 'https://other.example.test/steal'
    $blocked = $false
    try { $null = @(& $feature -Action List -SkipGraphConnect) } catch { $blocked = $_.Exception.Message -like '*invalid hardware token continuation link*' }
    Assert-TokenManagement $blocked 'Inventory rejects unexpected continuation destinations'
    $global:TokenManagementTest.NextUri = 'https://graph.microsoft.com:444/beta/directory/authenticationMethodDevices/hardwareOathDevices?page=2'
    $blocked = $false
    try { $null = @(& $feature -Action List -SkipGraphConnect) } catch { $blocked = $_.Exception.Message -like '*invalid hardware token continuation link*' }
    Assert-TokenManagement $blocked 'Inventory rejects continuation links on unexpected ports'
    $global:TokenManagementTest.NextUri = 'not-a-valid-uri'
    $worker = Join-Path (Split-Path $PSScriptRoot -Parent) 'Shared\Invoke-EntraToolboxOperation.ps1'
    $workerState = [hashtable]::Synchronized(@{ Fatal=''; Account=''; Tenant=''; Connected=$null })
    $queue = [Collections.Concurrent.ConcurrentQueue[object]]::new()
    & $worker -Path $feature -Parameters @{ Action='List'; SkipGraphConnect=$true } -Modules @() -Scopes @('Policy.Read.All') -Kind 'Run' -ExpectedTenant 'tenant-a' -RequestedTenant '' -Queue $queue -State $workerState 2>$null
    Assert-TokenManagement ($workerState.Fatal -like '*Manage-HardwareOathTokens.ps1 line *' -and $workerState.Fatal -like '*invalid hardware token continuation link*') 'Inventory worker reports the source location of a continuation-link failure'
    $global:TokenManagementTest.NextUri = ''
    $options = @{ Action='Assign'; TokenId=$global:TokenManagementTest.Token.id; ExpectedSerialNumber='0001'; UserPrincipalName='user@example.test'; ExpectedTenantId='tenant-a'; SkipGraphConnect=$true; Confirm=$false }
    $assigned = @(& $feature @options)
    Assert-TokenManagement ($assigned.Count -eq 1 -and $assigned[0].Status -eq 'assigned' -and $assigned[0].AssignedTo -eq 'user@example.test' -and $global:TokenManagementTest.Posts -eq 1 -and $global:TokenManagementTest.Retry -eq 3) 'Assignment returns assigned, not activated, and restores retry settings'
    $global:TokenManagementTest.Token.status = 'assigned'
    $blocked = $false
    try { & $feature @options } catch { $blocked = $_.Exception.Message -like '*no longer available*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Posts -eq 1) 'A token that became assigned is not reassigned'
    $global:TokenManagementTest.Token.status = 'available'
    $global:TokenManagementTest.Token.serialNumber = 'changed'
    $blocked = $false
    try { & $feature @options } catch { $blocked = $_.Exception.Message -like '*no longer available*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Posts -eq 1) 'A token whose confirmed serial changed cannot be assigned'
    $global:TokenManagementTest.Token.serialNumber = '0001'
    $global:TokenManagementTest.Token.assignedTo = [pscustomobject]@{}
    $blocked = $false
    try { & $feature @options } catch { $blocked = $_.Exception.Message -like '*no longer available*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Posts -eq 1) 'An assigned owner blocks assignment even if status says available'
    $global:TokenManagementTest.Token.assignedTo = $null
    $global:TokenManagementTest.Tenant = 'tenant-b'
    $blocked = $false
    try { & $feature @options } catch { $blocked = $_.Exception.Message -like '*confirmed tenant*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Posts -eq 1) 'Tenant mismatch blocks assignment'
    $global:TokenManagementTest.Tenant = 'tenant-a'
    $null = @(& $feature @options -WhatIf)
    Assert-TokenManagement ($global:TokenManagementTest.Posts -eq 1) 'WhatIf never assigns a token'
    $global:TokenManagementTest.Reject = $true
    $blocked = $false
    try { & $feature @options } catch { $blocked = $_.Exception.Message -like '*HTTP 403*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Retry -eq 3) 'Known Graph rejection is reported and retry settings restored'
    $global:TokenManagementTest.Reject = $false
    $global:TokenManagementTest.Unknown = $true
    $blocked = $false
    try { & $feature @options } catch { $blocked = $_.Exception.Message -like '*outcome is uncertain*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Retry -eq 3) 'Unknown Graph outcome is reported without a retry'
    $global:TokenManagementTest.Unknown = $false
    $global:TokenManagementTest.FailRestore = $true
    $blocked = $false
    try { & $feature @options } catch { $blocked = $_.Exception.Message -like '*retry settings could not be restored*may have completed*' }
    Assert-TokenManagement $blocked 'Retry-context restoration failure warns that assignment may have completed'
    $global:TokenManagementTest.FailRestore = $false
    $global:TokenManagementTest.Retry = 3
    $delete = @{ Action='Delete'; TokenId=$global:TokenManagementTest.Token.id; ExpectedSerialNumber='0001'; ExpectedTenantId='tenant-a'; SkipGraphConnect=$true; Confirm=$false }
    $result = @(& $feature @delete)
    Assert-TokenManagement ($result.Count -eq 1 -and $result[0].Status -eq 'Deleted' -and $global:TokenManagementTest.Deletes -eq 1 -and $global:TokenManagementTest.Retry -eq 3) 'Deletion reports success and restores retry settings'
    $global:TokenManagementTest.Token.assignedTo = [pscustomobject]@{ id='user-id' }
    $blocked = $false
    try { & $feature @delete } catch { $blocked = $_.Exception.Message -like '*no longer available and unassigned*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Deletes -eq 1) 'Assigned tokens cannot be deleted'
    $global:TokenManagementTest.Token.assignedTo = $null
    $global:TokenManagementTest.Token.status = 'assigned'
    $blocked = $false
    try { & $feature @delete } catch { $blocked = $_.Exception.Message -like '*no longer available and unassigned*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Deletes -eq 1) 'Deletion rejects a token that became unavailable'
    $global:TokenManagementTest.Token.status = 'available'
    $global:TokenManagementTest.Token.serialNumber = 'changed'
    $blocked = $false
    try { & $feature @delete } catch { $blocked = $_.Exception.Message -like '*token changed*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Deletes -eq 1) 'Deletion rejects a changed token serial'
    $global:TokenManagementTest.Token.serialNumber = '0001'
    $global:TokenManagementTest.Tenant = 'tenant-b'
    $blocked = $false
    try { & $feature @delete } catch { $blocked = $_.Exception.Message -like '*confirmed tenant*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Deletes -eq 1) 'Deletion rejects a changed tenant'
    $global:TokenManagementTest.Tenant = 'tenant-a'
    $null = @(& $feature @delete -WhatIf)
    Assert-TokenManagement ($global:TokenManagementTest.Deletes -eq 1) 'WhatIf never deletes a token'
    $global:TokenManagementTest.Reject = $true
    $blocked = $false
    try { & $feature @delete } catch { $blocked = $_.Exception.Message -like '*deletion (HTTP 403)*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Retry -eq 3) 'Known deletion rejection is reported and retry settings restored'
    $global:TokenManagementTest.Reject = $false
    $global:TokenManagementTest.Unknown = $true
    $blocked = $false
    try { & $feature @delete } catch { $blocked = $_.Exception.Message -like '*Deletion outcome is uncertain*' }
    Assert-TokenManagement ($blocked -and $global:TokenManagementTest.Retry -eq 3) 'Uncertain deletion does not retry'
    $global:TokenManagementTest.Unknown = $false
    $global:TokenManagementTest.FailRestore = $true
    $blocked = $false
    try { & $feature @delete } catch { $blocked = $_.Exception.Message -like '*retry settings could not be restored*deletion may have completed*' }
    Assert-TokenManagement $blocked 'Retry restoration failure warns that deletion may have completed'
    $global:TokenManagementTest.FailRestore = $false
    $global:TokenManagementTest.Retry = 3
    $global:TokenManagementTest.DeleteScope = $false
    $workerState = [hashtable]::Synchronized(@{ Fatal=''; Account=''; Tenant=''; Connected=$null })
    $queue = [Collections.Concurrent.ConcurrentQueue[object]]::new()
    & $worker -Path $feature -Parameters $delete -Modules @() -Scopes @('Policy.Read.All','Policy.ReadWrite.AuthenticationMethod') -Kind 'Run' -ExpectedTenant 'tenant-a' -RequestedTenant '' -Queue $queue -State $workerState 2>$null
    Assert-TokenManagement (-not $workerState.Fatal -and $global:TokenManagementTest.Connects -eq 1 -and $queue.Count -eq 1) 'Worker obtains the deletion permission without applying Device Cleanup restrictions'
    $global:TokenManagementTest.DeleteScope = $false
    $workerState = [hashtable]::Synchronized(@{ Fatal=''; Account=''; Tenant=''; Connected=$null })
    $cleanupPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'Features\Invoke-EntraDeviceCleanup.ps1'
    & $worker -Path $cleanupPath -Parameters @{ Action='Delete'; WhatIf=$false } -Modules @() -Scopes @('Policy.Read.All','Policy.ReadWrite.AuthenticationMethod') -Kind 'Run' -ExpectedTenant 'tenant-a' -RequestedTenant '' -Queue $queue -State $workerState 2>$null
    Assert-TokenManagement ($workerState.Fatal -like '*Device Cleanup*grant write permissions*' -and $global:TokenManagementTest.Connects -eq 1) 'Device Cleanup still requires write consent before delete confirmation'
} finally {
    $graphSession.Environment = $originalEnvironment
    Remove-Variable -Name TokenManagementTest -Scope Global -ErrorAction SilentlyContinue
}
