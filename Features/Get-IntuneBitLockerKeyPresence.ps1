#Requires -Version 5.1
<#
.SYNOPSIS
    Checks BitLocker recovery-key presence for Intune-managed Windows devices.

.DESCRIPTION
    Uses delegated Microsoft Graph permissions to match Intune-managed Windows
    devices with BitLocker recovery-key metadata and approximate device
    sign-in activity in Entra ID. Recovery-key values are never requested
    or returned.

.PARAMETER AllDevices
    Checks every Intune-managed Windows device in the tenant.

.PARAMETER CsvPath
    CSV containing DeviceId, ManagedDeviceId or Id, or DeviceName,
    ManagedDeviceName, Name or displayName.

.PARAMETER DeviceName
    One or more exact Intune device names. Ambiguous names are skipped.

.PARAMETER GroupNameOrId
    Entra group display name or object ID. Direct device members that are
    Intune-managed Windows devices are included.

.PARAMETER SkipGraphConnect
    Requires an existing Graph session with the required delegated scopes.

.PARAMETER PassThru
    Retained for consistency with other EntraToolbox features. Results are
    always returned as objects suitable for pipeline use.

.EXAMPLE
    .\Get-IntuneBitLockerKeyPresence.ps1 -DeviceName 'PC-001'

.EXAMPLE
    .\Get-IntuneBitLockerKeyPresence.ps1 -AllDevices -SkipGraphConnect -PassThru

.EXAMPLE
    .\Get-IntuneBitLockerKeyPresence.ps1 -GroupNameOrId 'Windows Devices'
#>
[CmdletBinding()]
param(
    [switch]$AllDevices,
    [string]$CsvPath,
    [string[]]$DeviceName,
    [string]$GroupNameOrId,
    [switch]$SkipGraphConnect,
    [switch]$PassThru
)

$hasDeviceNames = @($DeviceName | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -gt 0
$selectedSourceCount = 0
if ($AllDevices) { $selectedSourceCount++ }
if (-not [string]::IsNullOrWhiteSpace($CsvPath)) { $selectedSourceCount++ }
if ($hasDeviceNames) { $selectedSourceCount++ }
if (-not [string]::IsNullOrWhiteSpace($GroupNameOrId)) { $selectedSourceCount++ }
if ($selectedSourceCount -ne 1) {
    throw 'Specify exactly one source: -AllDevices, -CsvPath, -DeviceName, or -GroupNameOrId.'
}

$requiredScopes = @('BitlockerKey.ReadBasic.All', 'DeviceManagementManagedDevices.Read.All', 'Device.Read.All')
if (-not [string]::IsNullOrWhiteSpace($GroupNameOrId)) {
    $requiredScopes += @('Group.Read.All', 'GroupMember.Read.All')
}

if ($SkipGraphConnect) {
    $context = Get-MgContext
    if (-not $context) {
        throw "An existing Graph session with these delegated scopes is required: $($requiredScopes -join ', ')"
    }
    $missingScopes = @($requiredScopes | Where-Object { $_ -notin $context.Scopes })
    if ($missingScopes.Count -gt 0) {
        throw "An existing Graph session with these delegated scopes is required: $($requiredScopes -join ', ')"
    }
} else {
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome -ErrorAction Stop | Out-Null
}

function Get-GraphPagedCollection {
    param([Parameter(Mandatory)][string]$Uri)

    $results = [System.Collections.Generic.List[object]]::new()
    $nextUri = $Uri
    do {
        $page = Invoke-MgGraphRequest -Method GET -Uri $nextUri -OutputType PSObject -ErrorAction Stop
        if ($page.value) {
            $results.AddRange([object[]]$page.value)
        }
        $nextUri = $page.'@odata.nextLink'
    } while ($nextUri)
    return $results
}

function ConvertTo-GraphUtcDate {
    param($Value)

    if ($null -eq $Value) { return $null }
    if ($Value -is [DateTimeOffset]) { return $Value.ToUniversalTime() }
    if ($Value -is [DateTime]) {
        if ($Value.Kind -eq [DateTimeKind]::Unspecified) { $Value = [DateTime]::SpecifyKind($Value, [DateTimeKind]::Utc) }
        return ([DateTimeOffset]$Value).ToUniversalTime()
    }
    $parsed = [DateTimeOffset]::MinValue
    if ([DateTimeOffset]::TryParse([string]$Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsed)) {
        return $parsed.ToUniversalTime()
    }
    return $null
}

function Get-RequestedCsvValue {
    param(
        [Parameter(Mandatory)]$Row,
        [Parameter(Mandatory)][string[]]$ColumnNames
    )
    foreach ($columnName in $ColumnNames) {
        $property = $Row.PSObject.Properties[$columnName]
        if ($property -and -not [string]::IsNullOrWhiteSpace([string]$property.Value)) {
            return ([string]$property.Value).Trim()
        }
    }
    return ''
}

function Get-ManagedDevicesByProperty {
    param(
        [Parameter(Mandatory)][ValidateSet('deviceName','azureADDeviceId')][string]$Property,
        [Parameter(Mandatory)][string]$Value
    )

    $escaped = $Value.Replace("'", "''")
    $filter = [System.Uri]::EscapeDataString("$Property eq '$escaped'")
    $uri = "https://graph.microsoft.com/v1.0/deviceManagement/managedDevices?`$filter=$filter&`$select=id,deviceName,azureADDeviceId,operatingSystem"
    @(Get-GraphPagedCollection -Uri $uri | Where-Object { $_.operatingSystem -eq 'Windows' -and $_.$Property -eq $Value })
}

function Get-ManagedDeviceById {
    param([Parameter(Mandatory)][string]$Id)

    $encodedId = [System.Uri]::EscapeDataString($Id)
    $uri = "https://graph.microsoft.com/v1.0/deviceManagement/managedDevices/$($encodedId)?`$select=id,deviceName,azureADDeviceId,operatingSystem"
    try {
        $device = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType PSObject -ErrorAction Stop
    } catch {
        $exception = $_.Exception
        $status = if ($exception.Response) { $exception.Response.StatusCode } else { $exception.ResponseStatusCode }
        if ($status -eq 404) { return }
        throw
    }
    if ($device.id -eq $Id -and $device.operatingSystem -eq 'Windows') { return $device }
}

function Resolve-ManagedDeviceByName {
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Names
    )

    $resolved = [System.Collections.Generic.List[object]]::new()
    $seen = @{}
    foreach ($requestedName in $Names) {
        $name = $requestedName.Trim()
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        $matches = @(Get-ManagedDevicesByProperty -Property deviceName -Value $name)
        if ($matches.Count -eq 0) {
            Write-Warning "Managed device name '$name' could not be resolved."
            continue
        }
        if ($matches.Count -gt 1) {
            Write-Warning "Managed device name '$name' matched multiple devices. Skipping this ambiguous entry."
            continue
        }
        $device = $matches[0]
        if (-not $seen.ContainsKey([string]$device.id)) {
            $seen[[string]$device.id] = $true
            $resolved.Add($device)
        }
    }
    return $resolved
}

function Resolve-RequestedDevicesFromCsv {
    param(
        [Parameter(Mandatory)][string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "CSV file not found: $Path"
    }
    $rows = @(Import-Csv -LiteralPath $Path -ErrorAction Stop)
    if (-not $rows.Count) { throw "CSV file '$Path' is empty." }

    $idColumns = @('DeviceId','ManagedDeviceId','Id')
    $nameColumns = @('DeviceName','ManagedDeviceName','Name','displayName')
    $headers = @($rows[0].PSObject.Properties.Name)
    if (-not (@($headers | Where-Object { $_ -in $idColumns }).Count -or
            @($headers | Where-Object { $_ -in $nameColumns }).Count)) {
        throw "CSV must contain one of these headers: $($idColumns + $nameColumns -join ', ')"
    }

    $resolved = [System.Collections.Generic.List[object]]::new()
    $seen = @{}
    $requestedNames = [System.Collections.Generic.List[string]]::new()
    foreach ($row in $rows) {
        $id = Get-RequestedCsvValue -Row $row -ColumnNames $idColumns
        $name = Get-RequestedCsvValue -Row $row -ColumnNames $nameColumns
        if ($id) {
            $matches = @(Get-ManagedDeviceById -Id $id)
            if (-not $matches.Count) { $matches = @(Get-ManagedDevicesByProperty -Property azureADDeviceId -Value $id) }
            if ($matches.Count -eq 1) {
                $device = $matches[0]
                if (-not $seen.ContainsKey([string]$device.id)) {
                    $seen[[string]$device.id] = $true
                    $resolved.Add($device)
                }
            } elseif ($matches.Count -gt 1) {
                Write-Warning "Device ID '$id' matched multiple Intune-managed Windows devices. Skipping this ambiguous entry."
            } else {
                Write-Warning "Device ID '$id' did not match an Intune-managed Windows device."
            }
        } elseif ($name) {
            $requestedNames.Add($name)
        } else {
            Write-Warning 'Skipping CSV row because it contains no supported device identifier.'
        }
    }
    foreach ($device in (Resolve-ManagedDeviceByName -Names $requestedNames.ToArray())) {
        if (-not $seen.ContainsKey([string]$device.id)) {
            $seen[[string]$device.id] = $true
            $resolved.Add($device)
        }
    }
    return $resolved
}

function Resolve-GroupDeviceIds {
    param([Parameter(Mandatory)][string]$NameOrId)

    $normalizedInput = $NameOrId.Trim()
    if ([string]::IsNullOrWhiteSpace($normalizedInput)) { throw 'Enter an Entra group name or ID.' }
    $groupId = [guid]::Empty
    if ([guid]::TryParse($normalizedInput, [ref]$groupId)) {
        $groupUri = "https://graph.microsoft.com/v1.0/groups/$($groupId.ToString())?`$select=id,displayName"
        $group = Invoke-MgGraphRequest -Method GET -Uri $groupUri -OutputType PSObject -ErrorAction Stop
        if (-not $group.id) { throw "Entra group ID '$normalizedInput' was not found." }
    } else {
        $escapedName = $normalizedInput.Replace("'", "''")
        $filter = [System.Uri]::EscapeDataString("displayName eq '$escapedName'")
        $groupUri = "https://graph.microsoft.com/v1.0/groups?`$filter=$filter&`$select=id,displayName&`$top=2"
        $groupResponse = Invoke-MgGraphRequest -Method GET -Uri $groupUri -OutputType PSObject -ErrorAction Stop
        $groups = @($groupResponse.value)
        if ($groups.Count -eq 0) { throw "No Entra group named '$normalizedInput' was found." }
        if ($groups.Count -gt 1) { throw "More than one Entra group is named '$normalizedInput'. Use its group ID instead." }
        $group = $groups[0]
    }

    Write-Host "Fetching direct device members of Entra group '$($group.displayName)'..." -ForegroundColor Cyan
    $membersUri = "https://graph.microsoft.com/v1.0/groups/$($group.id)/members?`$select=id,deviceId&`$top=999"
    $members = Get-GraphPagedCollection -Uri $membersUri
    $deviceIds = @{}
    foreach ($member in $members) {
        if ($member.'@odata.type' -eq '#microsoft.graph.device' -and $member.deviceId) {
            $deviceIds[[string]$member.deviceId] = $true
        }
    }
    return $deviceIds
}

if ($AllDevices) {
    Write-Host 'Fetching all Intune-managed Windows devices...' -ForegroundColor Cyan
    $deviceFilter = [System.Uri]::EscapeDataString("operatingSystem eq 'Windows'")
    $managedDevicesUri = "https://graph.microsoft.com/v1.0/deviceManagement/managedDevices?`$filter=$deviceFilter&`$select=id,deviceName,azureADDeviceId"
    $devices = @(Get-GraphPagedCollection -Uri $managedDevicesUri)
} elseif ($CsvPath) {
    Write-Host 'Fetching requested Intune-managed Windows devices...' -ForegroundColor Cyan
    $devices = @(Resolve-RequestedDevicesFromCsv -Path $CsvPath)
} elseif ($DeviceName) {
    Write-Host 'Fetching requested Intune-managed Windows devices...' -ForegroundColor Cyan
    $devices = @(Resolve-ManagedDeviceByName -Names $DeviceName)
} else {
    $groupDeviceIds = Resolve-GroupDeviceIds -NameOrId $GroupNameOrId
    Write-Host 'Fetching Intune-managed Windows devices for the group...' -ForegroundColor Cyan
    $devices = @(
    foreach ($deviceId in $groupDeviceIds.Keys) {
        $matches = @(Get-ManagedDevicesByProperty -Property azureADDeviceId -Value $deviceId)
        if (-not $matches.Count) {
            Write-Warning "Group device '$deviceId' has no Intune-managed Windows device record."
        }
        $matches
    }
    )
}

if (-not $devices.Count) { return }

Write-Host 'Fetching BitLocker recovery-key metadata...' -ForegroundColor Cyan
$recoveryKeysUri = 'https://graph.microsoft.com/v1.0/informationProtection/bitlocker/recoveryKeys'
$selectedDeviceIds = @($devices | ForEach-Object { [string]$_.azureADDeviceId } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique)
$recoveryKeys = if ($AllDevices) {
    Get-GraphPagedCollection -Uri $recoveryKeysUri
} else {
    foreach ($deviceId in $selectedDeviceIds) {
        $filter = [System.Uri]::EscapeDataString("deviceId eq '$($deviceId.Replace("'", "''"))'")
        Get-GraphPagedCollection -Uri "${recoveryKeysUri}?`$filter=$filter"
    }
}
$newestKeyByDeviceId = @{}
$keyPresentByDeviceId = @{}
$invalidDateByDeviceId = @{}
foreach ($key in $recoveryKeys) {
    if ([string]::IsNullOrWhiteSpace([string]$key.deviceId)) { continue }
    $deviceId = [string]$key.deviceId
    $keyPresentByDeviceId[$deviceId] = $true
    $createdDateTime = ConvertTo-GraphUtcDate $key.createdDateTime
    if ($null -eq $createdDateTime) {
        Write-Warning "BitLocker key metadata for device '$deviceId' has an invalid creation date; the newest key date is unavailable."
        $invalidDateByDeviceId[$deviceId] = $true
        continue
    }
    if (-not $newestKeyByDeviceId.ContainsKey($deviceId) -or $createdDateTime -gt $newestKeyByDeviceId[$deviceId]) {
        $newestKeyByDeviceId[$deviceId] = $createdDateTime
    }
}

Write-Host 'Fetching Entra device sign-in activity...' -ForegroundColor Cyan
$entraUri = 'https://graph.microsoft.com/v1.0/devices'
$entraDevices = if ($AllDevices) {
    Get-GraphPagedCollection -Uri "${entraUri}?`$select=deviceId,approximateLastSignInDateTime"
} else {
    foreach ($deviceId in $selectedDeviceIds) {
        $filter = [System.Uri]::EscapeDataString("deviceId eq '$($deviceId.Replace("'", "''"))'")
        Get-GraphPagedCollection -Uri "${entraUri}?`$filter=$filter&`$select=deviceId,approximateLastSignInDateTime"
    }
}
$entraByDeviceId = @{}
$duplicateEntraIds = @{}
foreach ($entraDevice in $entraDevices) {
    $entraId = [string]$entraDevice.deviceId
    if ([string]::IsNullOrWhiteSpace($entraId)) { continue }
    if ($entraByDeviceId.ContainsKey($entraId)) {
        $duplicateEntraIds[$entraId] = $true
    } else {
        $entraByDeviceId[$entraId] = $entraDevice
    }
}
$activityByDeviceId = @{}
foreach ($deviceId in $selectedDeviceIds) {
    if ($duplicateEntraIds.ContainsKey($deviceId)) {
        Write-Warning "Entra device ID '$deviceId' matched multiple devices; last sign-in is unavailable."
    } elseif (-not $entraByDeviceId.ContainsKey($deviceId)) {
        Write-Warning "Entra device ID '$deviceId' could not be resolved; last sign-in is unavailable."
    } elseif ($null -ne $entraByDeviceId[$deviceId].approximateLastSignInDateTime) {
        $activity = ConvertTo-GraphUtcDate $entraByDeviceId[$deviceId].approximateLastSignInDateTime
        if ($null -eq $activity) {
            Write-Warning "Entra device ID '$deviceId' has an invalid last sign-in date."
        } else {
            $activityByDeviceId[$deviceId] = $activity
        }
    }
}

$results = foreach ($device in ($devices | Sort-Object deviceName, azureADDeviceId)) {
    $deviceId = [string]$device.azureADDeviceId
    $hasKey = -not [string]::IsNullOrWhiteSpace($deviceId) -and $keyPresentByDeviceId.ContainsKey($deviceId)
    [pscustomobject]@{
        DeviceName                   = [string]$device.deviceName
        ManagedDeviceId              = [string]$device.id
        AzureADDeviceId              = $deviceId
        BitLockerKeyPresent          = [bool]$hasKey
        NewestKeyCreatedDateTime     = if ($hasKey -and -not $invalidDateByDeviceId.ContainsKey($deviceId)) { $newestKeyByDeviceId[$deviceId] } else { $null }
        EntraLastSignInDateTime       = if ($activityByDeviceId.ContainsKey($deviceId)) { $activityByDeviceId[$deviceId] } else { $null }
    }
}

$results
