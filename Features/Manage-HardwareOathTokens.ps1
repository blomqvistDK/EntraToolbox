<#
.SYNOPSIS
    Lists, assigns, or deletes hardware OATH tokens.
.DESCRIPTION
    Uses Microsoft Graph beta. Assignment and deletion require a confirmed tenant
    and a fresh check that the token is available and unassigned.
.PARAMETER ExpectedSerialNumber
    Confirmed serial number; write operations reject a changed token record.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][ValidateSet('List','Assign','Delete')][string]$Action,
    [string]$TokenId,
    [string]$ExpectedSerialNumber,
    [string]$UserPrincipalName,
    [string]$ExpectedTenantId,
    [switch]$SkipGraphConnect,
    [switch]$PassThru
)

function ConvertTo-OathInventoryRow {
    param($Item)
    if ($Item.device) { $Item = $Item.device }
    if (-not $Item.id -or -not $Item.serialNumber -or -not $Item.status -or
        -not $Item.PSObject.Properties['assignedTo']) {
        throw 'Graph returned an incomplete hardware token record.'
    }
    [pscustomobject]@{
        SerialNumber = [string]$Item.serialNumber
        Status = [string]$Item.status
        IsAssigned = $null -ne $Item.assignedTo
        AssignedTo = [string]$Item.assignedTo.displayName
        AssignedToId = [string]$Item.assignedTo.id
        Manufacturer = [string]$Item.manufacturer
        Model = [string]$Item.model
        DisplayName = [string]$Item.displayName
        Interval = $Item.timeIntervalInSeconds
        HashFunction = [string]$Item.hashFunction
        LastUsedDateTime = $Item.lastUsedDateTime
        TokenId = [string]$Item.id
    }
}

$scopes = @('Policy.Read.All')
if ($Action -eq 'Assign') { $scopes += 'UserAuthenticationMethod.ReadWrite.All' }
if ($Action -eq 'Delete') { $scopes += 'Policy.ReadWrite.AuthenticationMethod' }
if (-not $SkipGraphConnect) { Connect-MgGraph -Scopes $scopes -NoWelcome -ErrorAction Stop | Out-Null }
$context = Get-MgContext -ErrorAction Stop
if (-not $context -or @($scopes | Where-Object { $_ -notin $context.Scopes }).Count) {
    throw 'A Graph session with the required permissions is required.'
}
if ($Action -in @('Assign','Delete') -and (-not $ExpectedTenantId -or $context.TenantId -ne $ExpectedTenantId)) {
    throw 'The Graph session must match the confirmed tenant before assignment or deletion.'
}
$environment = [Microsoft.Graph.PowerShell.Authentication.GraphSession]::Instance.Environment
if (-not $environment -or $environment.GraphEndpoint -notmatch '^https://graph\.microsoft\.com/?$' -or
    $environment.AzureADEndpoint -notmatch '^https://login\.microsoftonline\.com/?$') {
    throw 'Hardware OATH requires a healthy global Microsoft Graph session. Sign out and sign in again.'
}

# Validate absolute continuation links, but use relative request paths to preserve the Graph SDK session.
$inventoryUri = 'https://graph.microsoft.com/beta/directory/authenticationMethodDevices/hardwareOathDevices'
if ($Action -eq 'List') {
    $next = $inventoryUri
    do {
        $uri = [uri]$next
        if ($uri.Scheme -ne 'https' -or $uri.Host -ne 'graph.microsoft.com' -or -not $uri.IsDefaultPort -or $uri.UserInfo -or $uri.Fragment -or $uri.AbsolutePath -ne '/beta/directory/authenticationMethodDevices/hardwareOathDevices') {
            throw 'Graph returned an invalid hardware token continuation link.'
        }
        $response = Invoke-MgGraphRequest -Method GET -Uri $uri.PathAndQuery -OutputType PSObject -ErrorAction Stop
        if (-not $response.PSObject.Properties['value']) { throw 'Graph returned an invalid hardware token inventory response.' }
        foreach ($item in $response.value) { ConvertTo-OathInventoryRow $item }
        $next = [string]$response.'@odata.nextLink'
    } while ($next)
    return
}

$id = [guid]::Empty
if (-not [guid]::TryParse($TokenId, [ref]$id)) { throw 'Select a token with a valid ID.' }
if ($Action -eq 'Assign') {
    $UserPrincipalName = ([string]$UserPrincipalName).Trim()
    if ($UserPrincipalName -notmatch '^[^@\s/\\]+@[^@\s/\\]+$') { throw 'Enter a valid user principal name.' }
}
$device = Invoke-MgGraphRequest -Method GET -Uri "/beta/directory/authenticationMethodDevices/hardwareOathDevices/$id" -OutputType PSObject -ErrorAction Stop
$row = ConvertTo-OathInventoryRow $device
if (-not $ExpectedSerialNumber -or $row.TokenId -ne $id.ToString() -or $row.SerialNumber -cne $ExpectedSerialNumber -or $row.Status -ne 'available' -or $row.IsAssigned) {
    throw 'The token changed or is no longer available and unassigned. Reload the inventory.'
}
if ($Action -eq 'Delete') {
    if (-not $PSCmdlet.ShouldProcess($row.SerialNumber, 'Delete unassigned hardware OATH token')) { return }
    $operation = 'deletion'
    $request = @{ Method='DELETE'; Uri="/beta/directory/authenticationMethodDevices/hardwareOathDevices/$id"; ErrorAction='Stop' }
} else {
    if (-not $PSCmdlet.ShouldProcess("$($row.SerialNumber) to $UserPrincipalName", 'Assign hardware OATH token without activation')) { return }
    $operation = 'assignment'
    $userPath = [uri]::EscapeDataString($UserPrincipalName)
    $body = @{ device=@{ id=$row.TokenId } } | ConvertTo-Json -Compress
    $request = @{ Method='POST'; Uri="/beta/users/$userPath/authentication/hardwareOathMethods"; Body=$body; ContentType='application/json'; Debug=$false; Verbose=$false; ErrorAction='Stop' }
}
$previousRequestContext = Get-MgRequestContext -ErrorAction Stop
try {
    $null = Set-MgRequestContext -MaxRetry 0 -WhatIf:$false -Confirm:$false -ErrorAction Stop
    try {
        $null = Invoke-MgGraphRequest @request
    } catch {
        $httpStatus = 0
        if ($_.Exception.Response -and $_.Exception.Response.StatusCode) { $httpStatus = [int]$_.Exception.Response.StatusCode }
        elseif ($_.Exception.ResponseStatusCode) { $httpStatus = [int]$_.Exception.ResponseStatusCode }
        if ($httpStatus -in @(400,401,403,404,409,429)) {
            throw "Graph rejected the $operation (HTTP $httpStatus). Reload the inventory before retrying."
        }
        throw "$operation outcome is uncertain. Check the tenant inventory before retrying."
    }
} finally {
    try { $null = Set-MgRequestContext -MaxRetry $previousRequestContext.MaxRetry -WhatIf:$false -Confirm:$false -ErrorAction Stop }
    catch { throw "Graph retry settings could not be restored; $operation may have completed. Check the tenant inventory before retrying." }
}
if ($Action -eq 'Delete') { $row.Status = 'Deleted' }
else {
    $row.Status = 'assigned'
    $row.IsAssigned = $true
    $row.AssignedTo = $UserPrincipalName
}
$row
