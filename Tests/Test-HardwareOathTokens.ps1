#Requires -Version 5.1
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$feature = Join-Path (Split-Path $PSScriptRoot -Parent) 'Features\Import-HardwareOathTokens.ps1'
$manageFeature = Join-Path (Split-Path $PSScriptRoot -Parent) 'Features\Manage-HardwareOathTokens.ps1'
Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
$globalEnvironment = Get-MgEnvironment -Name Global
$graphSession = [Microsoft.Graph.PowerShell.Authentication.GraphSession]::Instance
$originalEnvironment = $graphSession.Environment
$graphSession.Environment = $globalEnvironment
$testDir = Join-Path ([IO.Path]::GetTempPath()) ('oath-tests-' + [guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $testDir)
function Assert-Oath([bool]$Condition, [string]$Message) {
    if (-not $Condition) { throw "FAIL: $Message" }
    Write-Host "PASS: $Message"
}
function Get-MgContext { [pscustomobject]@{ TenantId='test-tenant'; Scopes=@('Policy.ReadWrite.AuthenticationMethod','Policy.Read.All') } }
function Get-MgRequestContext { [pscustomobject]@{ MaxRetry=$global:OathTestState.RetryCount } }
function Set-MgRequestContext {
    [CmdletBinding(SupportsShouldProcess)]param([int]$MaxRetry)
    $global:OathTestState.RetryCount = $MaxRetry
}
function Invoke-MgGraphRequest {
    [CmdletBinding()]param($Method,$Uri,$Body,$ContentType,$OutputType)
    $global:OathTestState.Requests++
    if ($global:OathTestState.SessionPoisoned) { throw 'Synthetic invalid URI after absolute request' }
    if ([uri]::new($Uri, [UriKind]::RelativeOrAbsolute).IsAbsoluteUri) { $global:OathTestState.SessionPoisoned = $true }
    if ($Method -eq 'GET') {
        return [pscustomobject]@{ value=@([pscustomobject]@{ id='11111111-1111-1111-1111-111111111111'; serialNumber='0002'; status='available'; assignedTo=$null }) }
    }
    $bodyObject = $Body | ConvertFrom-Json
    Assert-Oath ($global:OathTestState.RetryCount -eq 0 -and $Method -eq 'POST' -and $Uri -eq '/beta/directory/authenticationMethodDevices/hardwareOathDevices' -and $bodyObject.secretKey) 'Upload uses a relative no-retry POST with a secret'
    if ($global:OathTestState.Reject) {
        $exception = [Exception]::new('Synthetic denied response containing SYNTHETICSECRET')
        $exception | Add-Member -NotePropertyName ResponseStatusCode -NotePropertyValue 403
        throw $exception
    }
    if ($bodyObject.serialNumber -eq '0001') { throw 'Synthetic failure containing SYNTHETICSECRET' }
    [pscustomobject]@{ id='mock-token' }
}
try {
    $csv = Join-Path $testDir 'tokens.csv'
    @(
        'SerialNumber;SecretKey;Manufacturer;Model;Interval;HashFunction'
        '0001;SYNTHETICSECRET;File Vendor;File Model;60;hmacsha256'
        '0002;ANOTHERSECRET;;;;'
    ) | Set-Content -LiteralPath $csv -Encoding UTF8
    $options = @{ InputPath=$csv; Manufacturer='Default Vendor'; Model='Default Model'; Interval='30'; HashFunction='hmacsha1' }
    $rows = @(& $feature -Action Preview @options)
    Assert-Oath ($rows.Count -eq 2 -and $rows[0].SerialNumber -eq '0001' -and $rows[0].Manufacturer -eq 'File Vendor' -and $rows[0].Interval -eq '60' -and $rows[1].Manufacturer -eq 'Default Vendor' -and $rows[1].Hash -eq 'hmacsha1') 'Preview preserves text serials and file settings override defaults'
    Assert-Oath (($rows | Out-String) -notmatch 'SYNTHETICSECRET|ANOTHERSECRET' -and @($rows | Where-Object Status -ne 'Ready').Count -eq 0) 'Preview contains no secrets'
    $global:OathTestState = @{ Requests=0; RetryCount=3 }
    $results = @(& $feature -Action Upload @options -ExpectedFingerprint $rows[0].Fingerprint -SelectedRows @(2,3) -ExpectedTenantId 'test-tenant' -SkipGraphConnect -Confirm:$false)
    Assert-Oath ($global:OathTestState.Requests -eq 2 -and $results[0].Status -eq 'Failed: outcome unknown' -and $results[1].Status -eq 'Created' -and $global:OathTestState.RetryCount -eq 3) 'Partial failures are reported, later tokens continue, and retry context is restored'
    Assert-Oath (($results | Out-String) -notmatch 'SYNTHETICSECRET|ANOTHERSECRET') 'Upload results do not leak secrets from Graph errors'
    $inventory = @(& $manageFeature -Action List -SkipGraphConnect)
    Assert-Oath ($inventory.Count -eq 1 -and $inventory[0].SerialNumber -eq '0002' -and -not $global:OathTestState.SessionPoisoned) 'Inventory loads after upload without corrupting the Graph session'
    $untrustedEnvironment = [Activator]::CreateInstance($globalEnvironment.GetType())
    $untrustedEnvironment.GraphEndpoint = 'https://other.example.test'
    $untrustedEnvironment.AzureADEndpoint = 'https://login.microsoftonline.com'
    $graphSession.Environment = $untrustedEnvironment
    $global:OathTestState.Requests = 0
    $blocked = $false
    try { & $feature -Action Upload @options -ExpectedFingerprint $rows[0].Fingerprint -SelectedRows @(3) -ExpectedTenantId 'test-tenant' -SkipGraphConnect -Confirm:$false } catch { $blocked = $_.Exception.Message -like '*healthy global Microsoft Graph session*' }
    Assert-Oath ($blocked -and $global:OathTestState.Requests -eq 0) 'Upload refuses an untrusted Graph destination before sending secrets'
    $graphSession.Environment = $globalEnvironment
    $global:OathTestState.Requests = 0
    $global:OathTestState.Reject = $true
    $denied = @(& $feature -Action Upload @options -ExpectedFingerprint $rows[0].Fingerprint -SelectedRows @(2) -ExpectedTenantId 'test-tenant' -SkipGraphConnect -Confirm:$false)
    Assert-Oath ($denied.Count -eq 1 -and $denied[0].Status -eq 'Failed' -and $denied[0].Detail -like '*HTTP 403*' -and ($denied | Out-String) -notlike '*SYNTHETICSECRET*') 'Known permission errors are classified without exposing the Graph error'
    $global:OathTestState.Reject = $false
    $global:OathTestState.Requests = 0
    $wrongTenant = $false
    try { & $feature -Action Upload @options -ExpectedFingerprint $rows[0].Fingerprint -SelectedRows @(2) -ExpectedTenantId 'another-tenant' -SkipGraphConnect -Confirm:$false } catch { $wrongTenant = $_.Exception.Message -like '*confirmed tenant*' }
    Assert-Oath ($wrongTenant -and $global:OathTestState.Requests -eq 0) 'A mismatched tenant cannot upload'
    $null = @(& $feature -Action Upload @options -ExpectedFingerprint $rows[0].Fingerprint -SelectedRows @(3) -ExpectedTenantId 'test-tenant' -SkipGraphConnect -Confirm:$false -WhatIf)
    Assert-Oath ($global:OathTestState.Requests -eq 0) 'WhatIf never uploads'
    Add-Content -LiteralPath $csv -Value '0003;THIRDSECRET;;;;'
    $rejected = $false
    try { & $feature -Action Upload @options -ExpectedFingerprint $rows[0].Fingerprint -SelectedRows @(2) -ExpectedTenantId 'test-tenant' -SkipGraphConnect -Confirm:$false } catch { $rejected = $_.Exception.Message -like '*changed since preview*' }
    Assert-Oath ($rejected -and $global:OathTestState.Requests -eq 0) 'Changed file blocks upload'
    @('SerialNumber,SecretKey','0001,AAA','0001,BBB') | Set-Content -LiteralPath $csv -Encoding UTF8
    $duplicates = @(& $feature -Action Preview @options)
    Assert-Oath ($duplicates.Count -eq 2 -and $duplicates[1].Status -like '*Duplicate serial*') 'Duplicate serials invalidate the preview'
    $blocked = $false
    try { & $feature -Action Upload @options -ExpectedFingerprint $duplicates[0].Fingerprint -SelectedRows @(2) -ExpectedTenantId 'test-tenant' -SkipGraphConnect -Confirm:$false } catch { $blocked = $_.Exception.Message -like '*invalid rows*' }
    Assert-Oath ($blocked -and $global:OathTestState.Requests -eq 0) 'Invalid unselected rows block the whole upload'
    @('SerialNumber,SecretKey,Manufacturer','0005,TESTKEY,"Vendor, Inc"') | Set-Content -LiteralPath $csv -Encoding UTF8
    $quoted = @(& $feature -Action Preview @options)
    Assert-Oath ($quoted.Count -eq 1 -and $quoted[0].Manufacturer -eq 'Vendor, Inc') 'CSV delimiter detection respects quoted commas'
    @('"SerialNumber";"SecretKey";"Manufacturer"','0007;TESTKEY;"Vendor; Inc"') | Set-Content -LiteralPath $csv -Encoding UTF8
    $quoted = @(& $feature -Action Preview @options)
    Assert-Oath ($quoted.Count -eq 1 -and $quoted[0].Manufacturer -eq 'Vendor; Inc') 'CSV delimiter detection handles quoted semicolon headers'

    $xlsx = Join-Path $testDir 'tokens.xlsx'
    Set-Content -LiteralPath $xlsx -Value 'synthetic input'
    $rejected = $false
    try { & $feature -Action Preview -InputPath $xlsx } catch { $rejected = $_.Exception.Message -eq 'Choose a CSV file.' }
    Assert-Oath $rejected 'Standalone preview rejects XLSX files'
    $rejected = $false
    try { & $feature -Action Upload -InputPath $xlsx } catch { $rejected = $_.Exception.Message -eq 'Choose a CSV file.' }
    Assert-Oath ($rejected -and $global:OathTestState.Requests -eq 0) 'Standalone upload rejects XLSX before contacting Graph'
    $rejected = $false
    try { & $feature -Action Sheets -InputPath $xlsx } catch [Management.Automation.ParameterBindingException] { $rejected = $true }
    Assert-Oath $rejected 'Worksheet listing is no longer an importer action'
    $rejected = $false
    try { & $feature -Action Preview -InputPath $csv -Worksheet 'Tokens' } catch [Management.Automation.ParameterBindingException] { $rejected = $true }
    Assert-Oath $rejected 'Worksheet is no longer an importer parameter'
} finally {
    $graphSession.Environment = $originalEnvironment
    if (Test-Path -LiteralPath $testDir) { Remove-Item -LiteralPath $testDir -Recurse -Force }
    Remove-Variable -Name OathTestState -Scope Global -ErrorAction SilentlyContinue
}
