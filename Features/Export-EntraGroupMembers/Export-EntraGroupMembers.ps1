#Requires -Version 5.1
<#
.SYNOPSIS
    Lists the members of an Entra group (users, devices and groups).

.DESCRIPTION
    Resolves an Entra group by display name or object ID and returns its
    members as objects, optionally including nested (transitive) members.
    Pipe the result to Export-Csv, or use the Export button in EntraToolbox.

.PARAMETER GroupNameOrId
    Entra group display name or object ID. A name must match exactly one group.

.PARAMETER IncludeNested
    Include members of nested groups (transitive membership).

.PARAMETER SkipGraphConnect
    Requires an existing Graph session with the required delegated scopes.

.PARAMETER PassThru
    Retained for consistency with other EntraToolbox features. Results are
    always returned as objects.

.EXAMPLE
    .\Export-EntraGroupMembers.ps1 -GroupNameOrId 'Finance' | Export-Csv .\Finance.csv -NoTypeInformation
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$GroupNameOrId,
    [switch]$IncludeNested,
    [switch]$SkipGraphConnect,
    [switch]$PassThru
)

$requiredScopes = @('Group.Read.All', 'GroupMember.Read.All')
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
        if ($page.value) { $results.AddRange([object[]]$page.value) }
        $nextUri = $page.'@odata.nextLink'
    } while ($nextUri)
    return $results
}

$identifier = $GroupNameOrId.Trim()
if ([string]::IsNullOrWhiteSpace($identifier)) { throw 'Specify a group name or ID.' }

$groupSelect = 'id,displayName'
$parsedId = [guid]::Empty
if ([guid]::TryParse($identifier, [ref]$parsedId)) {
    $groups = @(Get-GraphPagedCollection -Uri "https://graph.microsoft.com/v1.0/groups?`$filter=$([uri]::EscapeDataString("id eq '$parsedId'"))&`$select=$groupSelect")
} else {
    $escaped = $identifier.Replace("'", "''")
    $groups = @(Get-GraphPagedCollection -Uri "https://graph.microsoft.com/v1.0/groups?`$filter=$([uri]::EscapeDataString("displayName eq '$escaped'"))&`$select=$groupSelect")
}
if ($groups.Count -eq 0) { throw "No Entra group found for '$identifier'." }
if ($groups.Count -gt 1) { throw "Group name '$identifier' matches $($groups.Count) groups. Use the group object ID instead." }
$group = $groups[0]

$relationship = if ($IncludeNested) { 'transitiveMembers' } else { 'members' }
$select = 'id,displayName,userPrincipalName,mail,accountEnabled,jobTitle,department,deviceId,operatingSystem,operatingSystemVersion,trustType'
$members = @(Get-GraphPagedCollection -Uri "https://graph.microsoft.com/v1.0/groups/$($group.id)/$relationship?`$select=$select&`$top=999")

foreach ($member in $members) {
    $type = switch -Wildcard ([string]$member.'@odata.type') {
        '*.user' { 'User' }
        '*.device' { 'Device' }
        '*.group' { 'Group' }
        default { 'Other' }
    }
    [pscustomobject][ordered]@{
        GroupName         = $group.displayName
        GroupId           = $group.id
        MemberType        = $type
        DisplayName       = $member.displayName
        UserPrincipalName = $member.userPrincipalName
        Mail              = $member.mail
        AccountEnabled    = $member.accountEnabled
        JobTitle          = $member.jobTitle
        Department        = $member.department
        DeviceId          = $member.deviceId
        OperatingSystem   = $member.operatingSystem
        OSVersion         = $member.operatingSystemVersion
        TrustType         = $member.trustType
        Id                = $member.id
    }
}
