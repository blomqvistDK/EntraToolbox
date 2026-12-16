#Requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$ToolboxName,
    [string]$TenantId,
    [switch]$ValidateOnly
)

if ([Environment]::OSVersion.Platform -ne 'Win32NT') { throw 'The device-code test requires Windows.' }
if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'Start PowerShell with -STA to use the device-code test.' }
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Device-code sign-in test" Width="620" Height="390"
        MinWidth="480" MinHeight="330" WindowStartupLocation="CenterScreen">
    <Grid Margin="20">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="*"/>
            <RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/>
        </Grid.RowDefinitions>
        <TextBlock x:Name="TitleText" FontSize="20" FontWeight="SemiBold"/>
        <TextBlock Grid.Row="1" Margin="0,10,0,10" TextWrapping="Wrap"
                   Text="This test requests User.Read only. An existing Graph connection in this PowerShell process will be disconnected."/>
        <TextBox x:Name="Instructions" Grid.Row="2" IsReadOnly="True" TextWrapping="Wrap"
                 VerticalScrollBarVisibility="Auto" Padding="10"
                 Text="Click Sign in to begin."/>
        <TextBlock x:Name="StatusText" Grid.Row="3" Margin="0,10,0,10" TextWrapping="Wrap" Text="Not signed in"/>
        <StackPanel Grid.Row="4" Orientation="Horizontal" HorizontalAlignment="Right">
            <Button x:Name="SignInButton" Content="Sign in" MinWidth="90" Padding="12,5" Margin="0,0,8,0"/>
            <Button x:Name="CloseButton" Content="Close" MinWidth="90" Padding="12,5"/>
        </StackPanel>
    </Grid>
</Window>
'@
$reader = [System.Xml.XmlNodeReader]::new($xaml)
$window = [Windows.Markup.XamlReader]::Load($reader)
$window.FindName('TitleText').Text = "$ToolboxName device-code test"
$instructions = $window.FindName('Instructions')
$status = $window.FindName('StatusText')
$signIn = $window.FindName('SignInButton')
$close = $window.FindName('CloseButton')
$state = @{
    PowerShell = $null; Handle = $null; Output = $null; OutputIndex = 0
    CleanupRequired = $false; Closing = $false; HadCode = $false
}

$worker = {
    param([string]$RequestedTenant, [hashtable]$SharedState)
    $ErrorActionPreference = 'Stop'
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    $existing = Get-MgContext -ErrorAction Stop
    if ($existing) { Disconnect-MgGraph -ErrorAction Stop | Out-Null }
    $parameters = @{
        Scopes = @('User.Read')
        UseDeviceCode = $true
        ContextScope = 'Process'
        NoWelcome = $true
        ErrorAction = 'Stop'
    }
    if ($RequestedTenant) { $parameters.TenantId = $RequestedTenant }
    $SharedState.CleanupRequired = $true
    Connect-MgGraph @parameters
    $context = Get-MgContext -ErrorAction Stop
    if (-not $context -or -not $context.TenantId) { throw 'Sign-in did not return a Graph tenant.' }
    if ($RequestedTenant -and $context.TenantId -ine $RequestedTenant) {
        throw 'Sign-in returned a different tenant than requested.'
    }
    [pscustomobject]@{
        RecordType = 'DeviceCodeTestResult'
        Account = [string]$context.Account
        Tenant = [string]$context.TenantId
    }
}

$timer = [Windows.Threading.DispatcherTimer]::new()
$timer.Interval = [TimeSpan]::FromMilliseconds(150)
$timer.Add_Tick({
    while ($state.OutputIndex -lt $state.Output.Count) {
        $item = $state.Output[$state.OutputIndex]
        $state.OutputIndex++
        if ($item -is [string]) {
            $instructions.Text = $item
            $state.HadCode = $true
        } elseif ($item -and $item.PSObject.Properties['RecordType'] -and $item.RecordType -eq 'DeviceCodeTestResult') {
            $account = if ($item.Account) { $item.Account } else { '(not available)' }
            $status.Text = "Signed in as $account`nTenant: $($item.Tenant)"
        }
    }
    if (-not $state.Handle.IsCompleted) { return }
    $timer.Stop()
    try {
        $null = $state.PowerShell.EndInvoke($state.Handle)
        if ($state.PowerShell.HadErrors) {
            $message = ($state.PowerShell.Streams.Error | ForEach-Object { $_.Exception.Message }) -join "`n"
            throw $message
        }
        if (-not $state.HadCode) {
            $instructions.Text = 'No device code was displayed. The SDK may have reused a cached sign-in.'
        }
    } catch {
        if (-not $state.Closing) {
            $status.Text = "Sign-in failed: $($_.Exception.Message)"
            $instructions.Text = 'Sign-in did not complete. Check the error below and try again.'
        }
    } finally {
        $state.PowerShell.Dispose()
        $state.Output.Dispose()
        $state.PowerShell = $null
        $state.Handle = $null
        $state.Output = $null
        $signIn.IsEnabled = $true
    }
    if ($state.Closing) { $window.Close() }
}.GetNewClosure())

$signIn.Add_Click({
    if ($state.PowerShell) { return }
    $state.HadCode = $false
    $state.OutputIndex = 0
    $instructions.Text = 'Requesting device-code sign-in...'
    $status.Text = 'Signing in...'
    $signIn.IsEnabled = $false
    try {
        $state.Output = [Management.Automation.PSDataCollection[psobject]]::new()
        $state.PowerShell = [Management.Automation.PowerShell]::Create()
        [void]$state.PowerShell.AddScript($worker.ToString()).AddArgument($TenantId).AddArgument($state)
        $method = [Management.Automation.PowerShell].GetMethods() | Where-Object {
            $_.Name -eq 'BeginInvoke' -and $_.IsGenericMethodDefinition -and
            $_.GetGenericArguments().Count -eq 2 -and $_.GetParameters().Count -eq 2
        } | Select-Object -First 1
        if (-not $method) { throw 'PowerShell asynchronous output capture is unavailable.' }
        $arguments = [object[]]::new(2)
        $arguments[1] = $state.Output
        $state.Handle = $method.MakeGenericMethod(@([psobject], [psobject])).Invoke($state.PowerShell, $arguments)
        $timer.Start()
    } catch {
        if ($state.PowerShell) { $state.PowerShell.Dispose(); $state.PowerShell = $null }
        if ($state.Output) { $state.Output.Dispose(); $state.Output = $null }
        $signIn.IsEnabled = $true
        $status.Text = "Sign-in could not start: $($_.Exception.Message)"
    }
}.GetNewClosure())

$close.Add_Click({ $window.Close() }.GetNewClosure())
$window.Add_Closing({
    param($sender, $eventArgs)
    if ($state.PowerShell) {
        $eventArgs.Cancel = $true
        if (-not $state.Closing) {
            $state.Closing = $true
            $status.Text = 'Cancelling sign-in before closing...'
            if (-not $state.Handle.IsCompleted) {
                try { $null = $state.PowerShell.BeginStop($null, $null) }
                catch { $status.Text = "Unable to cancel sign-in: $($_.Exception.Message)" }
            }
        }
        return
    }
    if ($state.CleanupRequired) {
        try {
            Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
            $context = Get-MgContext -ErrorAction Stop
            if ($context) { Disconnect-MgGraph -ErrorAction Stop | Out-Null }
        } catch {
            [void][Windows.MessageBox]::Show("Unable to disconnect the test Graph session: $($_.Exception.Message)", 'Device-code test', 'OK', 'Warning')
        }
    }
}.GetNewClosure())

if ($ValidateOnly) {
    return [pscustomobject]@{ Window = $window; SignInButton = $signIn; Instructions = $instructions; Status = $status }
}
[void]$window.ShowDialog()
