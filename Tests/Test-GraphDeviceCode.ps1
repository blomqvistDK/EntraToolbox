#Requires -Version 5.1
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'Run this test in an STA PowerShell session.' }

$root = Split-Path $PSScriptRoot -Parent
$helper = Join-Path $root 'Shared\Test-GraphDeviceCode.ps1'
$testRoot = Join-Path ([IO.Path]::GetTempPath()) ('DeviceCodeTest-' + [guid]::NewGuid().ToString('N'))
$moduleRoot = Join-Path $testRoot 'Modules\Microsoft.Graph.Authentication'
$oldModulePath = $env:PSModulePath
$oldTestRoot = $env:DEVICE_CODE_TEST_ROOT
$oldScenario = $env:DEVICE_CODE_TEST_SCENARIO
$ui = $null
[void][IO.Directory]::CreateDirectory($moduleRoot)

@'
if ($env:DEVICE_CODE_TEST_SCENARIO -eq 'missing') { throw 'Mock authentication module unavailable.' }
$root = $env:DEVICE_CODE_TEST_ROOT
function Get-MgContext {
    $path = Join-Path $root 'context.txt'
    if (-not (Test-Path -LiteralPath $path)) { return }
    $kind = [IO.File]::ReadAllText($path)
    if ($kind -eq 'old') { return [pscustomobject]@{ Account='old@example.test'; TenantId='old-tenant' } }
    $tenant = if ($kind -eq 'wrong') { 'wrong-tenant' } else { 'test-tenant' }
    [pscustomobject]@{ Account='test@example.test'; TenantId=$tenant; Scopes=@('User.Read') }
}
function Disconnect-MgGraph {
    [IO.File]::AppendAllText((Join-Path $root 'events.txt'), "disconnect`n")
    $path = Join-Path $root 'context.txt'
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path }
}
function Connect-MgGraph {
    [CmdletBinding()]
    param([string[]]$Scopes, [switch]$UseDeviceCode, [string]$ContextScope, [switch]$NoWelcome, [string]$TenantId)
    if (($Scopes -join ',') -ne 'User.Read' -or -not $UseDeviceCode -or $ContextScope -ne 'Process' -or -not $NoWelcome) {
        throw 'Unexpected sign-in parameters.'
    }
    if ($env:DEVICE_CODE_TEST_SCENARIO -eq 'success' -and $TenantId -ne 'test-tenant') {
        throw 'Requested tenant was not passed to sign-in.'
    }
    if (Test-Path -LiteralPath (Join-Path $root 'context.txt')) { throw 'Existing context was not disconnected.' }
    [IO.File]::AppendAllText((Join-Path $root 'events.txt'), "connect`n")
    if ($env:DEVICE_CODE_TEST_SCENARIO -eq 'fail') { throw 'Mock sign-in failed.' }
    if ($env:DEVICE_CODE_TEST_SCENARIO -ne 'cached') { Write-Output 'Mock device-code instructions: ABCD' }
    if ($env:DEVICE_CODE_TEST_SCENARIO -eq 'cancel') { Start-Sleep -Seconds 30 }
    else { Start-Sleep -Milliseconds 700 }
    $kind = if ($env:DEVICE_CODE_TEST_SCENARIO -eq 'mismatch') { 'wrong' } else { 'new' }
    [IO.File]::WriteAllText((Join-Path $root 'context.txt'), $kind)
}
function Invoke-MgGraphRequest { throw 'Unexpected Graph data request.' }
Export-ModuleMember -Function Get-MgContext,Disconnect-MgGraph,Connect-MgGraph,Invoke-MgGraphRequest
'@ | Set-Content -LiteralPath (Join-Path $moduleRoot 'Microsoft.Graph.Authentication.psm1') -Encoding UTF8

function Assert-DeviceCodeTest {
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw "FAIL: $Message" }
    Write-Output "PASS: $Message"
}

function Wait-DeviceCodeTest {
    param([scriptblock]$Condition, [int]$TimeoutSeconds = 12)
    $clock = [Diagnostics.Stopwatch]::StartNew()
    while (-not (& $Condition)) {
        if ($clock.Elapsed.TotalSeconds -ge $TimeoutSeconds) { throw 'Timed out waiting for the test window.' }
        $frame = [Windows.Threading.DispatcherFrame]::new()
        $tick = [Windows.Threading.DispatcherTimer]::new()
        $tick.Interval = [TimeSpan]::FromMilliseconds(100)
        $tick.Add_Tick({ $this.Stop(); $frame.Continue = $false }.GetNewClosure())
        $tick.Start()
        [Windows.Threading.Dispatcher]::PushFrame($frame)
    }
}

function Start-DeviceCodeTest {
    param([string]$Scenario, [string]$Tenant = '')
    $env:DEVICE_CODE_TEST_SCENARIO = $Scenario
    foreach ($file in 'context.txt','events.txt') {
        $path = Join-Path $testRoot $file
        if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path }
    }
    & $helper -ToolboxName 'Test Toolbox' -TenantId $Tenant -ValidateOnly
}

function Click-DeviceCodeSignIn {
    param($Window)
    $Window.SignInButton.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent))
}

try {
    $env:DEVICE_CODE_TEST_ROOT = $testRoot
    $env:PSModulePath = (Join-Path $testRoot 'Modules') + [IO.Path]::PathSeparator + $oldModulePath
    $ui = Start-DeviceCodeTest -Scenario success -Tenant 'test-tenant'
    [IO.File]::WriteAllText((Join-Path $testRoot 'context.txt'), 'old')
    Assert-DeviceCodeTest (-not (Test-Path -LiteralPath (Join-Path $testRoot 'events.txt'))) 'Building the window does not authenticate or disconnect'
    Click-DeviceCodeSignIn $ui
    Wait-DeviceCodeTest { $ui.Instructions.Text -like '*ABCD*' }
    Assert-DeviceCodeTest (-not $ui.SignInButton.IsEnabled -and $ui.Status.Text -eq 'Signing in...') 'Device-code instructions appear while sign-in is pending'
    Wait-DeviceCodeTest { $ui.SignInButton.IsEnabled }
    Assert-DeviceCodeTest ($ui.Status.Text -like '*test@example.test*test-tenant*') 'Successful sign-in shows account and tenant'
    $events = [IO.File]::ReadAllText((Join-Path $testRoot 'events.txt'))
    Assert-DeviceCodeTest ($events -eq "disconnect`nconnect`n") 'Existing context is disconnected before sign-in'
    $ui.Window.Close(); $ui = $null
    $events = [IO.File]::ReadAllText((Join-Path $testRoot 'events.txt'))
    Assert-DeviceCodeTest ($events -eq "disconnect`nconnect`ndisconnect`n" -and -not (Test-Path -LiteralPath (Join-Path $testRoot 'context.txt'))) 'Closing disconnects the test session'

    $ui = Start-DeviceCodeTest -Scenario cached
    Click-DeviceCodeSignIn $ui
    Wait-DeviceCodeTest { $ui.SignInButton.IsEnabled }
    Assert-DeviceCodeTest ($ui.Instructions.Text -like '*No device code*' -and $ui.Status.Text -like '*test@example.test*') 'Cached sign-in does not claim a code was shown'
    $ui.Window.Close(); $ui = $null

    $ui = Start-DeviceCodeTest -Scenario mismatch -Tenant 'test-tenant'
    Click-DeviceCodeSignIn $ui
    Wait-DeviceCodeTest { $ui.SignInButton.IsEnabled }
    Assert-DeviceCodeTest ($ui.Status.Text -like '*different tenant*') 'Tenant mismatch is reported'
    $ui.Window.Close(); $ui = $null
    Assert-DeviceCodeTest (-not (Test-Path -LiteralPath (Join-Path $testRoot 'context.txt'))) 'Closing disconnects a mismatched tenant session'

    foreach ($scenario in 'fail','missing') {
        $ui = Start-DeviceCodeTest -Scenario $scenario
        Click-DeviceCodeSignIn $ui
        Wait-DeviceCodeTest { $ui.SignInButton.IsEnabled }
        Assert-DeviceCodeTest ($ui.Status.Text -like '*failed*') "$scenario error is surfaced"
        $ui.Window.Close(); $ui = $null
    }

    $ui = Start-DeviceCodeTest -Scenario cancel
    Click-DeviceCodeSignIn $ui
    Wait-DeviceCodeTest { $ui.Instructions.Text -like '*ABCD*' }
    $ui.Window.Close()
    Wait-DeviceCodeTest { $ui.Status.Text -eq 'Cancelling sign-in before closing...' -and $ui.SignInButton.IsEnabled }
    Assert-DeviceCodeTest (-not (Test-Path -LiteralPath (Join-Path $testRoot 'context.txt'))) 'Closing during sign-in cancels the worker without leaving a session'
    $ui = $null
} finally {
    if ($ui) { $ui.Window.Close() }
    $env:PSModulePath = $oldModulePath
    $env:DEVICE_CODE_TEST_ROOT = $oldTestRoot
    $env:DEVICE_CODE_TEST_SCENARIO = $oldScenario
    Remove-Item -LiteralPath $testRoot -Recurse -Force -ErrorAction Stop
}
