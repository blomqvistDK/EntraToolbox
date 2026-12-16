#Requires -Version 5.1
<#
.SYNOPSIS
    Entra Toolbox: a WPF parameter and output interface for the bundled Entra scripts.
.DESCRIPTION
    Run on Windows in an STA session. Task implementations remain in the feature
    scripts. Microsoft Graph submodules are checked per task, never auto-installed.
    Uses delegated sign-in; required scopes follow the selected script.
.PARAMETER TenantId
    Optional tenant ID used for sign-in and checked before each operation.
.PARAMETER ScriptsRoot
    Root containing the feature scripts, normally this launcher's Features directory.
.PARAMETER ValidateOnly
    Build and lay out the interface without authentication or showing a window.
.EXAMPLE
    powershell.exe -STA -File .\Invoke-EntraToolbox-GUI.ps1
.EXAMPLE
    pwsh.exe -STA -File .\Invoke-EntraToolbox-GUI.ps1 -TenantId 'your-tenant-id'
.NOTES
        Deployment: copy the entire EntraToolbox folder, preserving these paths
        relative to the GUI directory:
            Features\Add-MembersToAADGroup\Add-MembersToEntraGroup.ps1
            Features\Create-AADGroups\Create-EntraSecurityGroupsFromCsv.ps1
            Features\Export-EntraGroupMembers\Export-EntraGroupMembers.ps1
            Features\Get-PrimaryPCFromEntraUsers\Get-PrimaryPCFromEntraUsers.ps1
            Features\Get-DevicesLastUser.ps1
            Features\Get-UserAuthMethodReport.ps1
            Features\Get-IntuneBitLockerKeyPresence.ps1
            Features\Import-HardwareOathTokens.ps1
            Features\Manage-HardwareOathTokens.ps1
            Features\Invoke-EntraDeviceCleanup.ps1
            Features\ExtensionAttributes\Set-ExtensionAttribute.ps1
            Shared\Invoke-EntraToolboxOperation.ps1
            Shared\Set-ToolboxTaskbar.ps1
            EntraToolbox.ico
        Use the matching updated versions of these scripts, including their optional
        GUI integration parameters. Do not flatten the subfolders. -ScriptsRoot can
        point to another directory containing the same structure as Features.
        Shared is always resolved beside the GUI, independently of -ScriptsRoot.
        Tests\Test-EntraToolbox.ps1 is optional for offline validation, not required to run.
        See README.md for standalone feature commands and prerequisites.
        The Microsoft Graph modules below must also be installed on the destination.

    Version 1.0. Requires Microsoft.Graph.Authentication. Task-specific dependencies:
    Microsoft.Graph.Groups, Microsoft.Graph.Users,
    Microsoft.Graph.Identity.DirectoryManagement, Microsoft.Graph.Reports.
    User Authentication Methods optionally requires Az.Accounts and
    Az.OperationalInsights when a Log Analytics workspace ID is supplied.
    Install missing modules with Install-Module <module> -Scope CurrentUser.
#>
[CmdletBinding()]
param(
    [string]$TenantId,
    [string]$ScriptsRoot,
    [switch]$ValidateOnly
)

if (-not $PSBoundParameters.ContainsKey('ScriptsRoot')) {
    $ScriptsRoot = Join-Path $PSScriptRoot 'Features'
}

if ([Environment]::OSVersion.Platform -ne 'Win32NT') { throw 'Entra Toolbox requires Windows.' }
if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'Start PowerShell with -STA to use Entra Toolbox.' }
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
$script:EntraRoot = $ScriptsRoot
$script:RequestedTenant = $TenantId
$script:ConnectedTenant = ''
# Excel needs a BOM to read UTF-8 (æ/ø/å); PowerShell 7 'UTF8' omits it.
$script:Utf8BomEncoding = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }
$script:IsDark = $true
$script:Job = $null
$script:Runspace = $null
$script:CloseRequested = $false

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Entra Toolbox" Width="1280" Height="900" MinWidth="1050" MinHeight="720"
        WindowStartupLocation="CenterScreen" Background="{DynamicResource BgBrush}"
        FontFamily="Segoe UI" FontSize="12" Foreground="{DynamicResource TextBrush}">
 <Window.Resources>
  <SolidColorBrush x:Key="BgBrush" Color="#191c22"/>
  <SolidColorBrush x:Key="SurfaceBrush" Color="#252b34"/>
  <SolidColorBrush x:Key="InputBgBrush" Color="#20252d"/>
  <SolidColorBrush x:Key="TextBrush" Color="#e6e9ef"/>
  <SolidColorBrush x:Key="SubTextBrush" Color="#9ca8b7"/>
  <SolidColorBrush x:Key="BorderBrush2" Color="#39424e"/>
  <SolidColorBrush x:Key="AccentBrush" Color="#dc3545"/>
  <SolidColorBrush x:Key="AccentHover" Color="#bd2130"/>
  <SolidColorBrush x:Key="SelectionBrush" Color="#49272e"/>
  <SolidColorBrush x:Key="SuccessBrush" Color="#36c18f"/>
  <SolidColorBrush x:Key="WarningBrush" Color="#fbbf24"/>
  <SolidColorBrush x:Key="ErrorBrush" Color="#ff8791"/>
  <SolidColorBrush x:Key="SecondaryBrush" Color="#2c3541"/>
  <SolidColorBrush x:Key="SecondaryBtnHover" Color="#303946"/>
  <SolidColorBrush x:Key="DisabledBackground" Color="#30343b"/>
  <SolidColorBrush x:Key="DisabledBorder" Color="#454b54"/>
  <SolidColorBrush x:Key="DisabledForeground" Color="#8b93a1"/>
  <Style TargetType="TextBlock"><Setter Property="Foreground" Value="{DynamicResource TextBrush}"/></Style>
  <Style TargetType="Button">
   <Setter Property="Foreground" Value="{DynamicResource TextBrush}"/>
   <Setter Property="Background" Value="{DynamicResource SurfaceBrush}"/>
   <Setter Property="BorderBrush" Value="{DynamicResource BorderBrush2}"/><Setter Property="BorderThickness" Value="1"/>
   <Setter Property="FontSize" Value="12"/><Setter Property="Padding" Value="10,5"/><Setter Property="Margin" Value="0,0,6,0"/>
   <Setter Property="Cursor" Value="Hand"/>
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
    <Border x:Name="ButtonBorder" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="3" Padding="{TemplateBinding Padding}">
     <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
    </Border>
    <ControlTemplate.Triggers>
     <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="ButtonBorder" Property="Background" Value="{DynamicResource SecondaryBtnHover}"/></Trigger>
     <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="ButtonBorder" Property="BorderBrush" Value="{DynamicResource AccentBrush}"/></Trigger>
     <Trigger Property="IsPressed" Value="True"><Setter TargetName="ButtonBorder" Property="Opacity" Value="0.8"/></Trigger>
     <Trigger Property="IsEnabled" Value="False"><Setter TargetName="ButtonBorder" Property="Background" Value="{DynamicResource DisabledBackground}"/><Setter TargetName="ButtonBorder" Property="BorderBrush" Value="{DynamicResource DisabledBorder}"/><Setter Property="Foreground" Value="{DynamicResource DisabledForeground}"/></Trigger>
    </ControlTemplate.Triggers>
   </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="PrimaryBtn" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
   <Setter Property="Background" Value="{DynamicResource AccentBrush}"/><Setter Property="BorderBrush" Value="{DynamicResource AccentBrush}"/><Setter Property="Foreground" Value="White"/>
   <Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Padding" Value="12,6"/><Setter Property="BorderThickness" Value="0"/>
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
    <Border x:Name="PrimaryButtonBorder" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="3" Padding="{TemplateBinding Padding}">
     <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
    </Border>
    <ControlTemplate.Triggers>
     <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="PrimaryButtonBorder" Property="Background" Value="{DynamicResource AccentHover}"/></Trigger>
     <Trigger Property="IsPressed" Value="True"><Setter TargetName="PrimaryButtonBorder" Property="Opacity" Value="0.8"/></Trigger>
     <Trigger Property="IsEnabled" Value="False"><Setter TargetName="PrimaryButtonBorder" Property="Background" Value="{DynamicResource DisabledBackground}"/><Setter TargetName="PrimaryButtonBorder" Property="BorderBrush" Value="{DynamicResource DisabledBorder}"/><Setter TargetName="PrimaryButtonBorder" Property="BorderThickness" Value="1"/><Setter Property="Foreground" Value="{DynamicResource DisabledForeground}"/></Trigger>
    </ControlTemplate.Triggers>
   </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="TertiaryBtn" TargetType="Button">
   <Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource SubTextBrush}"/>
   <Setter Property="FontSize" Value="11"/><Setter Property="Padding" Value="6,3"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Cursor" Value="Hand"/>
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
    <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
   </ControlTemplate></Setter.Value></Setter>
   <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource TextBrush}"/></Trigger></Style.Triggers>
  </Style>
  <Style TargetType="TextBox">
   <Setter Property="Foreground" Value="{DynamicResource TextBrush}"/><Setter Property="Background" Value="{DynamicResource InputBgBrush}"/>
   <Setter Property="BorderBrush" Value="{DynamicResource BorderBrush2}"/><Setter Property="CaretBrush" Value="{DynamicResource TextBrush}"/>
   <Setter Property="BorderThickness" Value="1"/><Setter Property="FontSize" Value="12"/><Setter Property="Padding" Value="6,4"/><Setter Property="MinHeight" Value="26"/>
   <Setter Property="VerticalContentAlignment" Value="Center"/>
   <Style.Triggers><Trigger Property="IsFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource AccentBrush}"/></Trigger></Style.Triggers>
  </Style>
  <Style TargetType="CheckBox"><Setter Property="Foreground" Value="{DynamicResource TextBrush}"/><Setter Property="FontSize" Value="12"/><Setter Property="Margin" Value="0,4,0,0"/><Setter Property="VerticalContentAlignment" Value="Center"/></Style>
  <Style TargetType="ComboBox">
   <Setter Property="Foreground" Value="{DynamicResource TextBrush}"/><Setter Property="Background" Value="{DynamicResource InputBgBrush}"/>
   <Setter Property="BorderBrush" Value="{DynamicResource BorderBrush2}"/><Setter Property="FontSize" Value="12"/><Setter Property="MinHeight" Value="26"/>
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBox">
    <Grid>
     <ToggleButton Focusable="False" ClickMode="Press" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
      <ToggleButton.Template><ControlTemplate TargetType="ToggleButton"><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="2"><Path Data="M 0 0 L 4 4 L 8 0 Z" Fill="{DynamicResource SubTextBrush}" Width="8" Height="5" Stretch="Fill" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,9,0"/></Border></ControlTemplate></ToggleButton.Template>
     </ToggleButton>
     <ContentPresenter Content="{TemplateBinding SelectionBoxItem}" Margin="7,4,26,4" IsHitTestVisible="False" VerticalAlignment="Center"/>
     <Popup Name="PART_Popup" IsOpen="{TemplateBinding IsDropDownOpen}" Placement="Bottom" AllowsTransparency="True" Focusable="False">
      <Border Background="{DynamicResource InputBgBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1" MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}">
       <ScrollViewer MaxHeight="300"><ItemsPresenter/></ScrollViewer>
      </Border>
     </Popup>
    </Grid>
   </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style TargetType="ComboBoxItem">
   <Setter Property="Foreground" Value="{DynamicResource TextBrush}"/><Setter Property="Padding" Value="7,4"/>
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBoxItem"><Border x:Name="ItemBorder" Padding="{TemplateBinding Padding}" Background="Transparent"><ContentPresenter/></Border><ControlTemplate.Triggers><Trigger Property="IsHighlighted" Value="True"><Setter TargetName="ItemBorder" Property="Background" Value="{DynamicResource SelectionBrush}"/></Trigger><Trigger Property="IsSelected" Value="True"><Setter TargetName="ItemBorder" Property="Background" Value="{DynamicResource SelectionBrush}"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="NavItem" TargetType="RadioButton">
   <Setter Property="Foreground" Value="{DynamicResource SubTextBrush}"/><Setter Property="FontSize" Value="12"/><Setter Property="Padding" Value="10,7"/><Setter Property="Margin" Value="0,1"/>
   <Setter Property="BorderThickness" Value="3,0,0,0"/><Setter Property="BorderBrush" Value="Transparent"/><Setter Property="Cursor" Value="Hand"/>
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton"><Border x:Name="NavBorder" Background="Transparent" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center"/></Border><ControlTemplate.Triggers>
    <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="NavBorder" Property="Background" Value="{DynamicResource SecondaryBrush}"/><Setter Property="Foreground" Value="{DynamicResource TextBrush}"/></Trigger>
    <Trigger Property="IsChecked" Value="True"><Setter TargetName="NavBorder" Property="Background" Value="{DynamicResource SelectionBrush}"/><Setter Property="BorderBrush" Value="{DynamicResource AccentBrush}"/><Setter Property="Foreground" Value="{DynamicResource TextBrush}"/><Setter Property="FontWeight" Value="SemiBold"/></Trigger>
   </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style TargetType="TabControl"><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabControl"><ContentPresenter ContentSource="SelectedContent"/></ControlTemplate></Setter.Value></Setter></Style>
  <Style x:Key="FeatureTabs" TargetType="TabControl">
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabControl">
    <Grid><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
     <Grid Margin="0,0,0,10">
      <TabPanel x:Name="Headers" IsItemsHost="True"/>
      <Border x:Name="LockOverlay" Background="Transparent" Visibility="Collapsed"/>
     </Grid>
     <ContentPresenter Grid.Row="1" ContentSource="SelectedContent"/>
    </Grid>
    <ControlTemplate.Triggers>
     <Trigger Property="Tag" Value="Busy"><Setter TargetName="LockOverlay" Property="Visibility" Value="Visible"/><Setter TargetName="Headers" Property="Opacity" Value="0.55"/></Trigger>
    </ControlTemplate.Triggers>
   </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="FeatureTabItem" TargetType="TabItem">
   <Setter Property="Foreground" Value="{DynamicResource SubTextBrush}"/><Setter Property="Padding" Value="14,7"/><Setter Property="Cursor" Value="Hand"/>
   <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabItem">
    <Border x:Name="TabBorder" Background="{DynamicResource SurfaceBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1" Padding="{TemplateBinding Padding}">
     <ContentPresenter ContentSource="Header" RecognizesAccessKey="True"/>
    </Border>
    <ControlTemplate.Triggers>
     <Trigger Property="IsSelected" Value="True"><Setter TargetName="TabBorder" Property="Background" Value="{DynamicResource SelectionBrush}"/><Setter TargetName="TabBorder" Property="BorderBrush" Value="{DynamicResource AccentBrush}"/><Setter Property="Foreground" Value="{DynamicResource TextBrush}"/><Setter Property="FontWeight" Value="SemiBold"/></Trigger>
     <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="TabBorder" Property="BorderBrush" Value="{DynamicResource AccentBrush}"/></Trigger>
    </ControlTemplate.Triggers>
   </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style TargetType="DataGrid">
   <Setter Property="Background" Value="{DynamicResource InputBgBrush}"/><Setter Property="Foreground" Value="{DynamicResource TextBrush}"/>
   <Setter Property="BorderBrush" Value="{DynamicResource BorderBrush2}"/><Setter Property="RowBackground" Value="{DynamicResource InputBgBrush}"/>
   <Setter Property="AlternatingRowBackground" Value="{DynamicResource SurfaceBrush}"/><Setter Property="GridLinesVisibility" Value="Horizontal"/>
   <Setter Property="HorizontalGridLinesBrush" Value="{DynamicResource BorderBrush2}"/><Setter Property="HeadersVisibility" Value="Column"/>
   <Setter Property="IsReadOnly" Value="True"/><Setter Property="AutoGenerateColumns" Value="True"/><Setter Property="CanUserAddRows" Value="False"/>
    <Setter Property="EnableRowVirtualization" Value="True"/><Setter Property="ColumnWidth" Value="Auto"/><Setter Property="MinRowHeight" Value="30"/>
  </Style>
  <Style TargetType="DataGridColumnHeader"><Setter Property="Background" Value="{DynamicResource SurfaceBrush}"/><Setter Property="Foreground" Value="{DynamicResource SubTextBrush}"/><Setter Property="Padding" Value="10,8"/><Setter Property="BorderBrush" Value="{DynamicResource BorderBrush2}"/><Setter Property="BorderThickness" Value="0,0,1,1"/></Style>
  <Style TargetType="DataGridCell"><Setter Property="Padding" Value="8,5"/><Setter Property="BorderThickness" Value="0"/><Style.Triggers><Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource SelectionBrush}"/><Setter Property="Foreground" Value="{DynamicResource TextBrush}"/></Trigger></Style.Triggers></Style>
  <Style TargetType="ToolTip"><Setter Property="Background" Value="{DynamicResource SurfaceBrush}"/><Setter Property="Foreground" Value="{DynamicResource TextBrush}"/><Setter Property="BorderBrush" Value="{DynamicResource BorderBrush2}"/></Style>
 </Window.Resources>
 <Grid>
  <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
  <Border Background="{DynamicResource SurfaceBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="0,0,0,1" Padding="16,8">
   <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
    <StackPanel VerticalAlignment="Center"><TextBlock Text="Entra Toolbox" FontSize="21" FontWeight="SemiBold"/><TextBlock Text="Manage Entra users, groups, devices and user-device affinity." FontSize="11" Foreground="{DynamicResource SubTextBrush}" Margin="0,2,0,0"/></StackPanel>
    <StackPanel Grid.Column="1" Orientation="Horizontal" VerticalAlignment="Center">
     <TextBlock Text="v1.0" FontSize="11" Foreground="{DynamicResource SubTextBrush}" VerticalAlignment="Center" Margin="0,0,12,0"/>
     <Button x:Name="ThemeButton" Style="{StaticResource TertiaryBtn}" Content="Light theme" ToolTip="Switch to the light theme"/>
    </StackPanel>
   </Grid>
  </Border>
  <Grid Grid.Row="1" Margin="8,8,12,8"><Grid.ColumnDefinitions><ColumnDefinition Width="196" MinWidth="176"/><ColumnDefinition Width="10"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
   <Border Background="{DynamicResource SurfaceBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1">
    <Grid>
     <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
     <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
      <StackPanel x:Name="Navigation" Margin="8,4"/>
     </ScrollViewer>
     <Border x:Name="ConnectionPanel" Grid.Row="1" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="0,1,0,0" Padding="10,9">
      <StackPanel>
       <TextBlock Text="Microsoft Graph" FontSize="10" FontWeight="SemiBold" Foreground="{DynamicResource SubTextBrush}" Margin="0,0,0,5"/>
       <StackPanel Orientation="Horizontal" Margin="0,0,0,7">
        <Ellipse x:Name="ConnectionStatusLight" Width="8" Height="8" Fill="{DynamicResource ErrorBrush}" VerticalAlignment="Center" Margin="0,0,6,0" ToolTip="Not connected"/>
        <TextBlock x:Name="ConnectionText" Text="Not connected" FontSize="11" VerticalAlignment="Center"/>
       </StackPanel>
       <TextBlock x:Name="AccountText" Text="" FontSize="11" FontWeight="SemiBold" TextTrimming="CharacterEllipsis" Margin="0,0,0,3"/>
       <TextBlock x:Name="TenantText" Text="" FontSize="11" Foreground="{DynamicResource SubTextBrush}" TextTrimming="CharacterEllipsis" Margin="0,0,0,7"/>
       <StackPanel Orientation="Horizontal"><Button x:Name="ConnectButton" Content="Sign in" ToolTip="Sign in to Microsoft Graph"/><Button x:Name="DisconnectButton" Content="Sign out" ToolTip="Sign out of Microsoft Graph" IsEnabled="False"/></StackPanel>
      </StackPanel>
     </Border>
    </Grid>
   </Border>
   <Grid Grid.Column="2" Margin="4,2,0,0"><Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
    <StackPanel Margin="4,0,4,10"><TextBlock x:Name="PageTitle" FontSize="19" FontWeight="SemiBold"/><TextBlock x:Name="PageDescription" FontSize="11" Margin="0,3,0,0" Foreground="{DynamicResource SubTextBrush}" TextWrapping="Wrap"/></StackPanel>
    <TabControl x:Name="PagesHost" Grid.Row="1" Margin="4,0,0,0"/>
   </Grid>
  </Grid>
 </Grid>
</Window>
'@
$script:Window = [Windows.Markup.XamlReader]::Load([Xml.XmlNodeReader]::new($xaml))
. (Join-Path $PSScriptRoot 'Shared\Set-ToolboxTaskbar.ps1')
Set-ToolboxTaskbar -Window $script:Window -IconPath (Join-Path $PSScriptRoot 'EntraToolbox.ico') -LauncherPath $PSCommandPath -AppId 'BlomqvistDK.EntraToolbox' -DisplayName 'Entra Toolbox'
$script:PagesHost = $script:Window.FindName('PagesHost')
$script:Navigation = $script:Window.FindName('Navigation')
$script:Pages = [Collections.Generic.List[object]]::new()
# Menu sections are created up front so menu order is independent of page creation order.
$script:NavSections = [ordered]@{}
foreach ($sectionName in @('User-Device Affinity','Groups','Users','Devices')) {
    $heading = [Windows.Controls.TextBlock]::new(); $heading.Text = $sectionName.ToUpperInvariant(); $heading.FontSize = 10; $heading.FontWeight = 'SemiBold'
    $heading.Margin = [Windows.Thickness]::new(8,14,0,6)
    $heading.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty,'SubTextBrush')
    $items = [Windows.Controls.StackPanel]::new()
    [void]$script:Navigation.Children.Add($heading); [void]$script:Navigation.Children.Add($items)
    $script:NavSections[$sectionName] = $items
}

function New-EntraButton {
    param([string]$Text, [string]$Tip, [switch]$Primary, [string]$Glyph)
    $button = [Windows.Controls.Button]::new()
    if ($Primary) { $button.Style = $script:Window.FindResource('PrimaryBtn') }
    if ($Glyph) {
        $button.Content = $Glyph
        $button.FontFamily = [Windows.Media.FontFamily]::new('Segoe MDL2 Assets')
        $button.Width = 30
        $button.Padding = [Windows.Thickness]::new(5)
    } else { $button.Content = $Text }
    $button.ToolTip = $Tip
    [Windows.Automation.AutomationProperties]::SetName($button, $Tip)
    return $button
}

function Update-EntraCheckListSummary {
    param($Panel)
    $state = $Panel.Tag
    $selected = @($Panel.Children | Where-Object { $_.IsChecked } | ForEach-Object { [string]$_.Content })
    $state.Summary.Text = if ($selected.Count) { $selected -join ', ' } else { $state.Placeholder }
    $state.Summary.Opacity = if ($selected.Count) { 1 } else { 0.7 }
    $state.Toggle.ToolTip = if ($selected.Count) { "Selected: $($selected -join ', ')" } else { $state.Tip }
}

function Add-EntraField {
    param($Page, [string]$Key, [string]$Label, [string]$Kind = 'Text', [string[]]$Options, [string]$Default, [string]$Tip)
    $field = [Windows.Controls.StackPanel]::new()
    $field.Margin = [Windows.Thickness]::new(0,0,12,8)
    $labelBlock = [Windows.Controls.TextBlock]::new()
    $labelBlock.Text = $Label
    $labelBlock.FontSize = 11
    $labelBlock.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'SubTextBrush')
    $labelBlock.Margin = [Windows.Thickness]::new(0,0,0,2)
    if ($Page.CompactForm) { $field.Margin = [Windows.Thickness]::new(0,0,12,4) }
    # Fields flow in a WrapPanel, so each kind gets a width that fits its content instead of a half-page column.
    switch ($Kind) {
        'Choice' { $field.MinWidth = 140 }
        'Check' { $field.Margin = [Windows.Thickness]::new(0,17,16,$field.Margin.Bottom); $field.VerticalAlignment = 'Top' }
        'CheckList' { $field.Width = 220 }
        { $_ -in @('File','Save','Lines') } { $field.Width = 360 }
        default { $field.Width = if ($Key -match 'Days$') { 150 } else { 220 } }
    }
    if ($Kind -eq 'Choice') {
        $inputControl = [Windows.Controls.ComboBox]::new()
        foreach ($option in $Options) { [void]$inputControl.Items.Add($option) }
        $inputControl.SelectedIndex = 0
        $typeface = [Windows.Media.Typeface]::new('Segoe UI')
        $longest = ($Options | ForEach-Object { [Windows.Media.FormattedText]::new([string]$_, [Globalization.CultureInfo]::CurrentUICulture, 'LeftToRight', $typeface, 12, [Windows.Media.Brushes]::Black, 1.0).WidthIncludingTrailingWhitespace } | Measure-Object -Maximum).Maximum
        $inputControl.Width = [Math]::Max(140, [Math]::Ceiling($longest) + 44)
    } elseif ($Kind -eq 'Check') {
        $inputControl = [Windows.Controls.CheckBox]::new()
        $inputControl.Content = $Label
    } elseif ($Kind -eq 'CheckList') {
        # Multi-select dropdown: a ComboBox-styled toggle opening a popup of checkboxes (ComboBox itself closes on every click).
        $inputControl = [Windows.Controls.StackPanel]::new()
        foreach ($option in $Options) {
            $check = [Windows.Controls.CheckBox]::new()
            $check.Content = $option
            $check.Margin = [Windows.Thickness]::new(7,4,7,4)
            $check.Padding = [Windows.Thickness]::new(6,0,0,0)
            $check.Tag = $inputControl
            $check.Add_Checked({ param($sender,$eventArgs) Update-EntraCheckListSummary $sender.Tag })
            $check.Add_Unchecked({ param($sender,$eventArgs) Update-EntraCheckListSummary $sender.Tag })
            [void]$inputControl.Children.Add($check)
        }
        $toggle = [Windows.Markup.XamlReader]::Parse(@'
<ToggleButton xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" MinHeight="26" HorizontalContentAlignment="Stretch">
 <ToggleButton.Template><ControlTemplate TargetType="ToggleButton">
  <Border Background="{DynamicResource InputBgBrush}" BorderBrush="{DynamicResource BorderBrush2}" BorderThickness="1" CornerRadius="2">
   <Grid><Path Data="M 0 0 L 4 4 L 8 0 Z" Fill="{DynamicResource SubTextBrush}" Width="8" Height="5" Stretch="Fill" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,9,0"/>
   <ContentPresenter Margin="7,4,26,4" VerticalAlignment="Center"/></Grid>
  </Border>
 </ControlTemplate></ToggleButton.Template>
</ToggleButton>
'@)
        $summary = [Windows.Controls.TextBlock]::new()
        $summary.TextTrimming = 'CharacterEllipsis'
        $summary.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'TextBrush')
        $toggle.Content = $summary
        $toggle.ToolTip = $Tip
        [Windows.Automation.AutomationProperties]::SetName($toggle, $Label)
        $popupBorder = [Windows.Controls.Border]::new()
        $popupBorder.BorderThickness = [Windows.Thickness]::new(1)
        $popupBorder.SetResourceReference([Windows.Controls.Border]::BackgroundProperty, 'InputBgBrush')
        $popupBorder.SetResourceReference([Windows.Controls.Border]::BorderBrushProperty, 'BorderBrush2')
        $popupScroll = [Windows.Controls.ScrollViewer]::new()
        $popupScroll.MaxHeight = 300
        $popupScroll.VerticalScrollBarVisibility = 'Auto'
        $popupScroll.Content = $inputControl
        $popupBorder.Child = $popupScroll
        $minWidthBinding = [Windows.Data.Binding]::new('ActualWidth'); $minWidthBinding.Source = $toggle
        [void]$popupBorder.SetBinding([Windows.FrameworkElement]::MinWidthProperty, $minWidthBinding)
        $popup = [Windows.Controls.Primitives.Popup]::new()
        $popup.PlacementTarget = $toggle
        $popup.Placement = 'Bottom'
        $popup.StaysOpen = $false
        $popup.AllowsTransparency = $true
        $popup.Child = $popupBorder
        $popup.Tag = $toggle
        $openBinding = [Windows.Data.Binding]::new('IsChecked'); $openBinding.Source = $toggle; $openBinding.Mode = 'TwoWay'
        [void]$popup.SetBinding([Windows.Controls.Primitives.Popup]::IsOpenProperty, $openBinding)
        # While open, the outside click that closes the popup must not immediately re-toggle it.
        $popup.Add_Opened({ param($sender,$eventArgs) $sender.Tag.IsHitTestVisible = $false })
        $popup.Add_Closed({ param($sender,$eventArgs) $sender.Tag.IsHitTestVisible = $true })
        $popupBorder.Tag = $toggle
        $popupBorder.Add_PreviewKeyDown({ param($sender,$eventArgs) if ($eventArgs.Key -eq 'Escape') { $sender.Tag.IsChecked = $false; [void]$sender.Tag.Focus(); $eventArgs.Handled = $true } })
        $toggle.Add_IsEnabledChanged({ param($sender,$eventArgs) if (-not $sender.IsEnabled) { $sender.IsChecked = $false } })
        $inputControl.Tag = @{ Toggle = $toggle; Summary = $summary; Popup = $popup; Tip = $Tip; Placeholder = $(if ($Default) { $Default } else { 'None selected' }) }
        Update-EntraCheckListSummary $inputControl
    } else {
        $inputControl = [Windows.Controls.TextBox]::new()
        $inputControl.Text = $Default
        if ($Kind -eq 'Lines') {
            $inputControl.AcceptsReturn = $true
            $inputControl.VerticalContentAlignment = 'Top'
            $inputControl.Height = if ($Page.CompactForm) { 60 } else { 74 }
            $inputControl.VerticalScrollBarVisibility = 'Auto'
        }
    }
    $inputControl.ToolTip = $Tip
    [Windows.Automation.AutomationProperties]::SetName($inputControl, $Label)
    if ($Kind -ne 'Check') { [void]$field.Children.Add($labelBlock) }
    if ($Kind -in @('File', 'Save')) {
        $fileGrid = [Windows.Controls.Grid]::new()
        [void]$fileGrid.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
        $browseColumn = [Windows.Controls.ColumnDefinition]::new(); $browseColumn.Width = [Windows.GridLength]::Auto
        [void]$fileGrid.ColumnDefinitions.Add($browseColumn)
        $browse = New-EntraButton -Glyph ([string][char]0xE8B7) -Tip "Browse: $Label"
        $browse.Margin = [Windows.Thickness]::new(6,0,0,0)
        [Windows.Controls.Grid]::SetColumn($browse,1)
        $browse.Tag = @{ Kind=$Kind; Key=$Key; Label=$Label; Input=$inputControl }
        $browse.Add_Click({
            param($sender,$eventArgs)
            $fieldInfo = $sender.Tag
            if ($fieldInfo.Kind -eq 'Save') { $dialog = [Microsoft.Win32.SaveFileDialog]::new(); $dialog.OverwritePrompt = $true; $dialog.DefaultExt = '.csv' }
            else { $dialog = [Microsoft.Win32.OpenFileDialog]::new() }
            $dialog.Filter = if ($fieldInfo.Key -eq 'MemberFile') { 'Text files (*.txt)|*.txt|All files (*.*)|*.*' } elseif ($fieldInfo.Key -eq 'TokenFile') { 'CSV files (*.csv)|*.csv' } else { 'CSV files (*.csv)|*.csv|All files (*.*)|*.*' }
            $dialog.Title = $fieldInfo.Label
            if ($dialog.ShowDialog($script:Window)) { $fieldInfo.Input.Text = $dialog.FileName }
        })
        [void]$fileGrid.Children.Add($inputControl); [void]$fileGrid.Children.Add($browse)
        [void]$field.Children.Add($fileGrid)
    } elseif ($Kind -eq 'CheckList') {
        [void]$field.Children.Add($inputControl.Tag.Toggle)
        [void]$field.Children.Add($inputControl.Tag.Popup)
    } else { [void]$field.Children.Add($inputControl) }
    [void]$Page.Form.Children.Add($field)
    $Page.Controls[$Key] = $inputControl
    $Page.Defaults[$Key] = @{ Kind=$Kind; Value=$Default }
    $Page.Fields[$Key] = $field
}

function Write-EntraActivity {
    param($Page, [string]$Message, [string]$Level = 'INFO')
    if ([string]::IsNullOrWhiteSpace($Message)) { return }
    $stamp = Get-Date -Format 'HH:mm:ss'
    $brushKey = switch ($Level) { 'ERROR' { 'ErrorBrush' } 'WARN' { 'WarningBrush' } 'OK' { 'SuccessBrush' } default { 'SubTextBrush' } }
    $paragraph = [Windows.Documents.Paragraph]::new()
    $paragraph.Margin = [Windows.Thickness]::new(0)
    $prefix = [Windows.Documents.Run]::new("$stamp  [$Level]  ")
    $prefix.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, $brushKey)
    [void]$paragraph.Inlines.Add($prefix)
    [void]$paragraph.Inlines.Add([Windows.Documents.Run]::new($Message))
    [void]$Page.Log.Document.Blocks.Add($paragraph)
    if ($Page.Log.Document.Blocks.Count -gt 5000) { $Page.Log.Document.Blocks.Remove($Page.Log.Document.Blocks.FirstBlock) }
    $Page.Log.ScrollToEnd()
    $Page.ActivitySummary.Text = "$stamp  [$Level]  $($Message -replace '\r?\n',' ')"
    $Page.ActivitySummary.ToolTip = $Message
    if ($Level -in @('ERROR','WARN')) { $Page.Activity.IsExpanded = $true }
}

function Get-EntraOutcomeCategory {
    param($Result)
    $values = @($Result.PSObject.Properties | Where-Object { $_.Name -in @('Status','Membership','ResolutionStatus','LookupError') } | ForEach-Object { [string]$_.Value } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
    $outcome = $values -join ' '
    if ($outcome -match '(?i)\bwhatif\b|\bpreview\b') { return 'Preview' }
    if ($outcome -match '(?i)fail|error|not found|missing|blocked') { return 'Failed' }
    if ($outcome -match '(?i)skip|already\s+(?:a\s+)?member|already\s+exists|already\s+disabled|same as target') { return 'Skipped' }
    if ($outcome -match '(?i)\b(?:added|created|reused|ok|deleted|removed|disabled|usersloggedonresolved|primaryuserresolved)\b') { return 'Success' }
    return 'Other'
}

function Format-EntraResultWarning {
    param($Result)
    $deviceNameProperty = $Result.PSObject.Properties['DeviceName']
    if ($deviceNameProperty -and -not [string]::IsNullOrWhiteSpace([string]$deviceNameProperty.Value)) {
        $lookupErrorProperty = $Result.PSObject.Properties['LookupError']
        $errorMessage = if ($lookupErrorProperty) { [string]$lookupErrorProperty.Value } else { '' }
        if ([string]::IsNullOrWhiteSpace($errorMessage)) {
            $errorMessage = @($Result.PSObject.Properties | Where-Object { $_.Name -in @('Status','Membership','ResolutionStatus') -and [string]$_.Value -match '(?i)fail|error|not found|missing|blocked' } | ForEach-Object { [string]$_.Value }) -join '; '
        }
        if ([string]::IsNullOrWhiteSpace($errorMessage)) { $errorMessage = 'Unspecified device warning' }
        return "DeviceName: $($deviceNameProperty.Value); Error: $errorMessage"
    }
    return ($Result | Out-String -Width 180).Trim()
}

function Add-EntraRunSummaryEntry {
    param($Job, [string]$Level, [string]$Message)
    if ($Job.Kind -eq 'Run' -and $Level -in @('INFO','WARN','ERROR') -and -not [string]::IsNullOrWhiteSpace($Message)) {
        [void]$Job.ActivityEntries.Add([pscustomobject]@{ Time=(Get-Date -Format 'HH:mm:ss'); Level=$Level; Message=$Message.Trim() })
    }
}

function Format-EntraDeviceCleanupEligibilitySummary {
    param([object[]]$Results, [switch]$Partial)
    $eligible = @($Results | Where-Object { $_.CanDelete -eq $true })
    $ineligible = @($Results | Where-Object { $_.CanDelete -ne $true })
    $lines = @(
        "Cleanup eligibility$(if ($Partial) { ' (partial run)' }):"
        "  Eligible for cleanup: $($eligible.Count)"
        "  Not eligible for cleanup: $($ineligible.Count)"
        '  Ineligible reasons:'
    )
    if ($ineligible.Count) {
        $reasonGroups = $ineligible | Group-Object -Property {
            $status = [string]$_.Status
            if ([string]::IsNullOrWhiteSpace($status)) { 'Reason not provided' } else { $status }
        } | Sort-Object Name
        foreach ($group in $reasonGroups) {
            $lines += "    $($group.Name): $($group.Count)"
        }
    } else {
        $lines += '    None'
    }
    $lines += 'Eligibility is based on inspection results; cleanup revalidates device records.'
    return $lines -join "`n"
}

function Format-EntraRunSummary {
    param($Job)
    $isDeviceCleanupInspection = $Job.Page -and $Job.Page.Id -eq 'DeviceCleanup' -and $Job.Parameters -and $Job.Parameters['Action'] -eq 'Inspect'
    if ($isDeviceCleanupInspection) {
        $totals = Format-EntraDeviceCleanupEligibilitySummary @($Job.Page.Results) -Partial:$Job.Cancelled
    } else {
        $totals = "Run summary$(if ($Job.Cancelled) { ' (partial)' }): Processed $($Job.Counts.Processed); Success $($Job.Counts.Success); Failed $($Job.Counts.Failed); Skipped $($Job.Counts.Skipped); Preview $($Job.Counts.Preview); Other $($Job.Counts.Other)"
    }
    if ($Job.ExecutionErrors) {
        if ($isDeviceCleanupInspection) { $totals += "`nExecution errors: $($Job.ExecutionErrors)" }
        else { $totals += "; Execution errors $($Job.ExecutionErrors)" }
    }
    $summary = ''
    $activityEntries = $Job.ActivityEntries.ToArray()
    $information = @($activityEntries | Where-Object Level -eq 'INFO')
    $warnings = @($activityEntries | Where-Object Level -eq 'WARN')
    $errors = @($activityEntries | Where-Object Level -eq 'ERROR')
    if ($information.Count) { $summary += "`nActivity:`n" + (($information | ForEach-Object { "  $($_.Time)  [INFO]  $($_.Message)" }) -join "`n") }
    if ($warnings.Count) { $summary += "`nWarnings ($($warnings.Count)):`n" + (($warnings | ForEach-Object { "  $($_.Time)  [WARN]  $($_.Message)" }) -join "`n") }
    if ($errors.Count) { $summary += "`nErrors ($($errors.Count)):`n" + (($errors | ForEach-Object { "  $($_.Time)  [ERROR]  $($_.Message)" }) -join "`n") }
    return ($summary.Trim() + "`n" + $totals).Trim()
}

function Get-EntraLines {
    param([string]$Text)
    return @($Text -split '\r?\n' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
}

function Read-EntraCsv {
    param([string]$Path, [string[]]$Headers, [char]$Delimiter = ',', [switch]$AnyHeader)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "File not found: $Path" }
    $rows = @(Import-Csv -LiteralPath $Path -Delimiter $Delimiter -ErrorAction Stop)
    if ($rows.Count -eq 0) { throw 'The CSV contains no data rows.' }
    $names = $rows[0].PSObject.Properties.Name
    $matched = @($Headers | Where-Object { $_ -in $names })
    if (($AnyHeader -and $matched.Count -eq 0) -or (-not $AnyHeader -and $matched.Count -ne $Headers.Count)) {
        throw "Required CSV headers: $($Headers -join ', ')"
    }
    return $rows
}

function Export-EntraResults {
    param($Page, [string]$Path)
    # -NoTypeInformation is required on Windows PowerShell 5.1 but obsolete (warns) on PowerShell 7.
    $exportOptions = @{ Encoding = $script:Utf8BomEncoding }
    if ($PSVersionTable.PSVersion.Major -lt 6) { $exportOptions.NoTypeInformation = $true }
    if ($Page.Id -eq 'Oath') { $Page.Results | Select-Object -Property * -ExcludeProperty Fingerprint | Export-Csv -LiteralPath $Path @exportOptions -ErrorAction Stop }
    else { $Page.Results | Export-Csv -LiteralPath $Path @exportOptions -ErrorAction Stop }
}

function Get-EntraOathPreviewArguments {
    param($Page)
    $path = $Page.Controls.TokenFile.Text.Trim()
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw 'Choose an existing CSV file.' }
    $extension = [IO.Path]::GetExtension($path).ToLowerInvariant()
    if ($extension -ne '.csv') { throw 'Choose a CSV file.' }
    return @{
        Action='Preview'; InputPath=$path
        Manufacturer=$Page.Controls.Manufacturer.Text.Trim(); Model=$Page.Controls.Model.Text.Trim()
        Interval=$(if ($Page.Controls.Interval.SelectedItem -in @('30','60')) { [string]$Page.Controls.Interval.SelectedItem } else { '' })
        HashFunction=$(if ($Page.Controls.HashFunction.SelectedItem -in @('hmacsha1','hmacsha256')) { [string]$Page.Controls.HashFunction.SelectedItem } else { '' })
    }
}

function Clear-EntraOathPreview {
    param($Page)
    $Page.OathPreviewReady = $false
    $Page.OathArguments = $null
    $Page.Results.Clear()
    Update-EntraResults $Page
    Update-EntraRunAvailability $Page
}

function Get-PrimaryPCSelection {
    param([string]$Selection)
    switch ($Selection) {
        'Latest associated Intune-managed PC' { return @{ DeviceSource='Entra'; DeviceMode='Latest' } }
        'All associated Windows PCs' { return @{ DeviceSource='Entra'; DeviceMode='All' } }
        'Most-used PCs (sign-in logs)' { return @{ DeviceSource='SignInLogs'; DeviceMode='Most' } }
        'All PCs (sign-in logs)' { return @{ DeviceSource='SignInLogs'; DeviceMode='All' } }
        default { throw 'Choose a device selection.' }
    }
}

function Update-EntraForm {
    param($Page)
    $controls = $Page.Controls
    switch ($Page.Id) {
        'Members' {
            $fromFile = $controls.Source.SelectedItem -eq 'Text file'
            $Page.Fields.MemberNames.Visibility = if ($fromFile) { 'Collapsed' } else { 'Visible' }
            $Page.Fields.MemberFile.Visibility = if ($fromFile) { 'Visible' } else { 'Collapsed' }
        }
        'PrimaryPC' {
            $sourceFields = @{ 'Group name'='GroupName'; 'Group ID'='GroupId'; 'User CSV'='CsvPath'; 'User UPNs'='UserPrincipalName' }
            foreach ($source in $sourceFields.Keys) {
                $Page.Fields[$sourceFields[$source]].Visibility = if ($controls.Source.SelectedItem -eq $source) { 'Visible' } else { 'Collapsed' }
            }
            $signInOnly = (Get-PrimaryPCSelection $controls.DeviceMode.SelectedItem).DeviceSource -eq 'SignInLogs'
            $Page.Fields.SignInFallback.Visibility = if ($signInOnly) { 'Collapsed' } else { 'Visible' }
            if ($signInOnly) { $controls.SignInFallback.IsChecked = $false }
            $controls.SignInDays.IsEnabled = $signInOnly -or [bool]$controls.SignInFallback.IsChecked
            Update-EntraRunAvailability $Page
        }
        'AuthMethods' {
            $showLogAnalyticsFields = -not [string]::IsNullOrWhiteSpace($controls.LogAnalyticsWorkspaceId.Text)
            foreach ($key in @('RegistrationLookbackDays','SignInLookbackDays')) {
                $Page.Fields[$key].Visibility = if ($showLogAnalyticsFields) { 'Visible' } else { 'Collapsed' }
            }
        }
        'LastUser' {
            $Page.Fields.DeviceName.Visibility = if ($controls.Source.SelectedItem -eq 'Device names') { 'Visible' } else { 'Collapsed' }
            $Page.Fields.CsvPath.Visibility = if ($controls.Source.SelectedItem -eq 'CSV file') { 'Visible' } else { 'Collapsed' }
            $Page.Fields.GroupNameOrId.Visibility = if ($controls.Source.SelectedItem -eq 'Entra group') { 'Visible' } else { 'Collapsed' }
        }
        'BitLocker' {
            $Page.Fields.DeviceName.Visibility = if ($controls.Source.SelectedItem -eq 'Device names') { 'Visible' } else { 'Collapsed' }
            $Page.Fields.CsvPath.Visibility = if ($controls.Source.SelectedItem -eq 'CSV file') { 'Visible' } else { 'Collapsed' }
            $Page.Fields.GroupNameOrId.Visibility = if ($controls.Source.SelectedItem -eq 'Entra group') { 'Visible' } else { 'Collapsed' }
            Update-EntraRunAvailability $Page
        }
        'DeviceCleanup' {
            $sourceFields = @{ 'CSV file'='CsvPath'; 'Entra lookup'='InactivityDays'; 'Device names'='DeviceNames' }
            foreach ($source in $sourceFields.Keys) {
                $Page.Fields[$sourceFields[$source]].Visibility = if ($controls.Source.SelectedItem -eq $source) { 'Visible' } else { 'Collapsed' }
            }
        }
        'Attributes' {
            $fromFile = $controls.Source.SelectedItem -eq 'CSV file'
            $Page.Fields.UserPrincipalName.Visibility = if ($fromFile) { 'Collapsed' } else { 'Visible' }
            $Page.Fields.CsvPath.Visibility = if ($fromFile) { 'Visible' } else { 'Collapsed' }
            $controls.Value.IsEnabled = $controls.Action.SelectedItem -eq 'Set'
        }
    }
}

function Get-EntraInvocation {
    param($Page)
    $controls = $Page.Controls
    $parameters = @{ SkipGraphConnect=$true; PassThru=$true }
    $summary = ''
    $preview = $false
    switch ($Page.Id) {
        'OathInventory' {
            $parameters.Action = 'List'
        }
        'Oath' {
            [void]$Page.Table.CommitEdit([Windows.Controls.DataGridEditingUnit]::Cell, $true)
            [void]$Page.Table.CommitEdit([Windows.Controls.DataGridEditingUnit]::Row, $true)
            if (-not $Page.OathPreviewReady -or -not $Page.OathArguments -or -not $Page.Results.Count -or
                @($Page.Results | Where-Object { $_.Status -ne 'Ready' }).Count) { throw 'Preview a valid file before uploading.' }
            $selected = @($Page.Results | Where-Object Include)
            if (-not $selected.Count) { throw 'Select at least one token to upload.' }
            if (-not $script:ConnectedTenant) { throw 'Sign in to the target tenant before uploading.' }
            $parameters = $Page.OathArguments.Clone()
            $parameters.Action = 'Upload'
            $parameters.ExpectedFingerprint = $Page.Results[0].Fingerprint
            $parameters.SelectedRows = [int[]]@($selected | ForEach-Object Row)
            $parameters.ExpectedTenantId = $script:ConnectedTenant
            $parameters.SkipGraphConnect = $true
            $parameters.PassThru = $true
            $parameters.Confirm = $false
            $summary = "Upload $($selected.Count) unassigned hardware OATH token(s)?"
        }
        'DeviceCleanup' {
            $parameters.Action = 'Inspect'
            if ($controls.FullVerification.IsChecked) { $parameters.FullVerification = $true }
            switch ([string]$controls.Source.SelectedItem) {
                'Entra lookup' {
                    $days = 0
                    if (-not [int]::TryParse($controls.InactivityDays.Text.Trim(), [ref]$days) -or $days -lt 1 -or $days -gt 3650) { throw 'Inactive days must be a whole number from 1 to 3650.' }
                    $parameters.Source = 'Entra'
                    $parameters.InactivityDays = $days
                }
                'Device names' {
                    $names = @(Get-EntraLines $controls.DeviceNames.Text)
                    if (-not $names.Count) { throw 'Enter at least one device name.' }
                    $parameters.Source = 'Names'
                    $parameters.DeviceName = [string[]]$names
                }
                default {
                    $path = $controls.CsvPath.Text.Trim()
                    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw 'Select an existing device CSV.' }
                    $parameters.CsvPath = $path
                }
            }
        }
        'Members' {
            $target = $controls.TargetGroupName.Text.Trim()
            if (-not $target) { throw 'Enter a target group name.' }
            $parameters.TargetGroupName = $target
            $parameters.MemberType = [string]$controls.MemberType.SelectedItem
            if ($controls.Source.SelectedItem -eq 'Text file') {
                $path = $controls.MemberFile.Text.Trim()
                if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw 'Select a valid member text file.' }
                $entries = @(Get-Content -LiteralPath $path | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
                $parameters.MemberFile = $path
            } else { $entries = @(Get-EntraLines $controls.MemberNames.Text); $parameters.MemberNames = [string[]]$entries }
            if ($entries.Count -eq 0) { throw 'Enter at least one member.' }
            $preview = [bool]$controls.WhatIf.IsChecked
            $parameters.WhatIf = $preview; $parameters.Confirm = $false
            $summary = "Add $($entries.Count) $($parameters.MemberType.ToLowerInvariant()) to group '$target'."
        }
        'ExportMembers' {
            $group = $controls.GroupNameOrId.Text.Trim()
            if (-not $group) { throw 'Enter an Entra group name or ID.' }
            $parameters.GroupNameOrId = $group
            $nested = [bool]$controls.IncludeNested.IsChecked
            if ($nested) { $parameters.IncludeNested = $true }
            $summary = "List $(if ($nested) { 'direct and nested' } else { 'direct' }) members of Entra group '$group'."
        }
        'Groups' {
            $path = $controls.CsvPath.Text.Trim()
            $rows = @(Read-EntraCsv -Path $path -Headers @('GroupName','Description') -Delimiter ';')
            if (@($rows | Where-Object { [string]::IsNullOrWhiteSpace($_.GroupName) }).Count) { throw 'Every CSV row needs a GroupName.' }
            $parameters.CsvPath = $path
            $summary = "Create or reuse $($rows.Count) security group(s) and add any nested group memberships in the CSV."
        }
        'PrimaryPC' {
            switch ($controls.Source.SelectedItem) {
                'Group name' {
                    $parameters.GroupName = $controls.GroupName.Text.Trim()
                    if (-not $parameters.GroupName) { throw 'Enter a group name.' }
                }
                'Group ID' {
                    $parameters.GroupId = $controls.GroupId.Text.Trim()
                    $parsedId = [guid]::Empty
                    if (-not [guid]::TryParse($parameters.GroupId,[ref]$parsedId)) { throw 'Group ID must be a GUID.' }
                }
                'User CSV' {
                    $parameters.CsvPath = $controls.CsvPath.Text.Trim()
                    [void](Read-EntraCsv -Path $parameters.CsvPath -Headers @('UserPrincipalName'))
                }
                'User UPNs' {
                    $upns = @(Get-EntraLines $controls.UserPrincipalName.Text)
                    if (-not $upns.Count) { throw 'Enter at least one user UPN.' }
                    $parameters.UserPrincipalName = [string[]]$upns
                }
                default { throw 'Choose a group name, group ID, user CSV, or user UPNs.' }
            }
            $parameters.NonInteractive = $true
            $selection = Get-PrimaryPCSelection $controls.DeviceMode.SelectedItem
            $parameters.DeviceSource = $selection.DeviceSource
            $parameters.DeviceMode = $selection.DeviceMode
            $parameters.OnlyIntuneDevices = [bool]$controls.OnlyIntuneDevices.IsChecked
            $parameters.Verbose = [bool]$controls.Verbose.IsChecked
            $parameters.SignInFallback = $parameters.DeviceSource -eq 'Entra' -and [bool]$controls.SignInFallback.IsChecked
            if ($parameters.SignInFallback -or $parameters.DeviceSource -eq 'SignInLogs') {
                $days = 0
                if (-not [int]::TryParse($controls.SignInDays.Text,[ref]$days) -or $days -lt 1 -or $days -gt 365) { throw 'Sign-in days must be 1-365.' }
                $parameters.SignInDays = $days
            }
        }
        'LastUser' {
            switch ($controls.Source.SelectedItem) {
                'Device names' { $names = @(Get-EntraLines $controls.DeviceName.Text); if (-not $names.Count) { throw 'Enter at least one device name.' }; $parameters.DeviceName = [string[]]$names }
                'CSV file' { $parameters.CsvPath = $controls.CsvPath.Text.Trim(); [void](Read-EntraCsv -Path $parameters.CsvPath -Headers @('DeviceId','ManagedDeviceId','Id','DeviceName','ManagedDeviceName','Name','displayName') -AnyHeader) }
                'Entra group' { $groupNameOrId = $controls.GroupNameOrId.Text.Trim(); if (-not $groupNameOrId) { throw 'Enter an Entra group name or ID.' }; $parameters.GroupNameOrId = $groupNameOrId; $summary = "Report on direct device members of Entra group '$groupNameOrId'." }
                'All devices' { }
                default { throw 'Choose device names, an Entra group, a CSV, or explicitly select All devices.' }
            }
            $parameters.UserMode = switch ($controls.UserMode.SelectedItem) {
                'Latest logged-on user' { 'Latest' }
                'Most logged-on user(s)' { 'Most' }
                'All logged-on users' { 'All' }
                default { throw 'Choose latest, most, or all logged-on users.' }
            }
            $selectedAttributes = @($controls.ExtensionAttributeNumbers.Children | Where-Object { $_.IsChecked } |
                ForEach-Object { [int]([string]$_.Content -replace '^extensionAttribute', '') })
            if ($selectedAttributes.Count) { $parameters.ExtensionAttributeNumbers = [int[]]$selectedAttributes }
        }
        'AuthMethods' {
            foreach ($key in @('RegistrationLookbackDays','SignInLookbackDays')) {
                $days = 0
                if (-not [int]::TryParse($controls[$key].Text.Trim(), [ref]$days) -or $days -lt 1 -or $days -gt 730) {
                    $label = if ($key -eq 'RegistrationLookbackDays') { 'Registration' } else { 'Sign-in' }
                    throw "$label lookback days must be a whole number from 1 to 730."
                }
                $parameters[$key] = $days
            }
            $workspaceId = $controls.LogAnalyticsWorkspaceId.Text.Trim()
            if ($workspaceId) {
                $parsedWorkspaceId = [guid]::Empty
                if (-not [guid]::TryParse($workspaceId,[ref]$parsedWorkspaceId)) { throw 'Log Analytics workspace ID must be a GUID, or blank to skip Log Analytics.' }
                $parameters.LogAnalyticsWorkspaceId = $parsedWorkspaceId.ToString()
            }
        }
        'BitLocker' {
            switch ([string]$controls.Source.SelectedItem) {
                'All devices' { $parameters.AllDevices = $true; $summary = 'Check BitLocker recovery-key presence for all Intune-managed Windows devices.' }
                'Device names' {
                    $names = @(Get-EntraLines $controls.DeviceName.Text)
                    if (-not $names.Count) { throw 'Enter at least one device name.' }
                    $parameters.DeviceName = [string[]]$names
                    $summary = "Check BitLocker recovery-key presence for $($names.Count) device name(s)."
                }
                'CSV file' {
                    $path = $controls.CsvPath.Text.Trim()
                    [void](Read-EntraCsv -Path $path -Headers @('DeviceId','ManagedDeviceId','Id','DeviceName','ManagedDeviceName','Name','displayName') -AnyHeader)
                    $parameters.CsvPath = $path
                    $summary = 'Check BitLocker recovery-key presence for devices listed in the CSV.'
                }
                'Entra group' {
                    $groupNameOrId = $controls.GroupNameOrId.Text.Trim()
                    if (-not $groupNameOrId) { throw 'Enter an Entra group name or ID.' }
                    $parameters.GroupNameOrId = $groupNameOrId
                    $summary = "Check direct Intune-managed device members of Entra group '$groupNameOrId'."
                }
                default { throw 'Choose all devices, device names, an Entra group, or a CSV file.' }
            }
        }
        'Attributes' {
            if ($controls.Source.SelectedItem -eq 'CSV file') {
                $parameters.CsvPath = $controls.CsvPath.Text.Trim()
                $users = @(Read-EntraCsv -Path $parameters.CsvPath -Headers @('UserPrincipalName'))
                if (@($users | Where-Object { [string]::IsNullOrWhiteSpace($_.UserPrincipalName) }).Count) { throw 'Every CSV row needs a UserPrincipalName.' }
            } else {
                $users = @(Get-EntraLines $controls.UserPrincipalName.Text)
                if (-not $users.Count) { throw 'Enter at least one UPN.' }
                $parameters.UserPrincipalName = [string[]]$users
            }
            $parameters.AttributeNumber = [int]$controls.AttributeNumber.SelectedItem
            $parameters.NonInteractive = $true
            if ($controls.Action.SelectedItem -eq 'Clear') { $parameters.Clear = $true; $displayValue = '(clear)' }
            else { if ([string]::IsNullOrWhiteSpace($controls.Value.Text)) { throw 'Enter a value or select Clear.' }; $parameters.Value = $controls.Value.Text; $displayValue = $parameters.Value }
            $preview = [bool]$controls.WhatIf.IsChecked; $parameters.WhatIf = $preview; $parameters.Confirm = $false
            $summary = "Update $($users.Count) user(s): extensionAttribute$($parameters.AttributeNumber) = $displayValue."
        }
    }
    if ($Page.Id -in @('PrimaryPC','LastUser')) {
        $path = $controls.OutputPath.Text.Trim()
        if (-not $path -or -not [IO.Path]::IsPathRooted($path) -or [IO.Path]::GetExtension($path) -ine '.csv') { throw 'Choose an absolute CSV output path.' }
        $parent = Split-Path -Parent $path
        if (-not (Test-Path -LiteralPath $parent -PathType Container)) { throw 'The output folder does not exist.' }
        $parameters.OutputPath = $path
    }
    return @{ Parameters=$parameters; Summary=$summary; Preview=$preview }
}

function Get-EntraRequirements {
    param($Page, [hashtable]$Parameters)
    $modules = @('Microsoft.Graph.Authentication') + $Page.Modules
    $scopes = @($Page.Scopes)
    if ($Page.Id -eq 'OathInventory' -and $Parameters['Action'] -eq 'Assign') {
        $scopes += 'UserAuthenticationMethod.ReadWrite.All'
    }
    if ($Page.Id -eq 'OathInventory' -and $Parameters['Action'] -eq 'Delete') {
        $scopes += 'Policy.ReadWrite.AuthenticationMethod'
    }
    if ($Page.Id -eq 'DeviceCleanup') {
        $cleanupCsvPath = [string]$Parameters['CsvPath']
        if (-not $cleanupCsvPath -and $Parameters.Count -eq 0 -and $Page.Controls.Source.SelectedItem -eq 'CSV file') {
            $cleanupCsvPath = $Page.Controls.CsvPath.Text.Trim()
        }
        if ($cleanupCsvPath) {
            foreach ($delimiter in @(',', ';')) {
                $sample = @(Import-Csv -LiteralPath $cleanupCsvPath -Delimiter $delimiter -Encoding UTF8 -ErrorAction Stop | Select-Object -First 1)
                if ($sample.Count -and @($sample[0].PSObject.Properties.Name | Where-Object { $_ -in @('serialNumber','Serial Number','Device Serial Number') }).Count) {
                    $scopes += 'DeviceManagementManagedDevices.Read.All'
                    break
                }
            }
        }
    }
    if ($Page.Id -eq 'DeviceCleanup' -and ($Parameters['Action'] -in @('Delete','Disable') -or $Parameters['FullVerification'] -or
        ($Parameters.Count -eq 0 -and ($Page.Controls.FullVerification.IsChecked -or -not $Page.Controls.Preview.IsChecked)))) {
        $scopes += @('DeviceManagementManagedDevices.Read.All','DeviceManagementServiceConfig.Read.All')
    }
    if ($Page.Id -eq 'DeviceCleanup' -and (($Parameters['Action'] -eq 'Delete' -and -not $Parameters['WhatIf']) -or
        ($Parameters.Count -eq 0 -and -not $Page.Controls.Preview.IsChecked))) {
        $scopes += @('Directory.AccessAsUser.All','DeviceManagementManagedDevices.ReadWrite.All','DeviceManagementServiceConfig.ReadWrite.All')
    }
    if ($Page.Id -eq 'DeviceCleanup' -and $Parameters['Action'] -eq 'Disable' -and -not $Parameters['WhatIf']) { $scopes += 'Directory.AccessAsUser.All' }
    if ($Page.Id -eq 'Members') {
        if ($Parameters.MemberType -eq 'Users') { $modules += 'Microsoft.Graph.Users' }
        if ($Parameters.MemberType -eq 'Devices') { $modules += 'Microsoft.Graph.Identity.DirectoryManagement' }
    }
    if ($Page.Id -eq 'PrimaryPC' -and ($Parameters['SignInFallback'] -or $Parameters['DeviceSource'] -eq 'SignInLogs' -or
        ($Parameters.Count -eq 0 -and ($Page.Controls.SignInFallback.IsChecked -or (Get-PrimaryPCSelection $Page.Controls.DeviceMode.SelectedItem).DeviceSource -eq 'SignInLogs')))) {
        $modules += 'Microsoft.Graph.Reports'; $scopes += 'AuditLog.Read.All'
    }
    if ($Page.Id -eq 'PrimaryPC' -and ($Parameters['OnlyIntuneDevices'] -or ($Parameters.Count -eq 0 -and $Page.Controls.OnlyIntuneDevices.IsChecked))) { $scopes += 'DeviceManagementManagedDevices.Read.All' }
    if ($Page.Id -eq 'LastUser' -and $Parameters.GroupNameOrId) { $scopes += @('Device.Read.All','Group.Read.All','GroupMember.Read.All') }
    if ($Page.Id -eq 'BitLocker' -and $Parameters.GroupNameOrId) { $scopes += @('Group.Read.All','GroupMember.Read.All') }
    if ($Page.Id -eq 'AuthMethods' -and -not [string]::IsNullOrWhiteSpace([string]$Parameters['LogAnalyticsWorkspaceId'])) {
        $modules += @('Az.Accounts','Az.OperationalInsights')
    }
    return @{ Modules=@($modules | Select-Object -Unique); Scopes=$scopes }
}

function Update-EntraResults {
    param($Page)
    if ($Page.Id -eq 'Oath' -and $Page.ContainsKey('OathSelectAll')) {
        [void]$Page.Table.CommitEdit([Windows.Controls.DataGridEditingUnit]::Cell, $true)
        [void]$Page.Table.CommitEdit([Windows.Controls.DataGridEditingUnit]::Row, $true)
    }
    $term = $Page.Filter.Text.Trim()
    if ($Page.Id -eq 'DeviceCleanup') {
        try {
            $visible = @(Select-EntraCleanupRows -Rows @($Page.Results.ToArray()) -Name $Page.Controls.NameFilter.Text `
                -JoinType ([string]$Page.Controls.JoinFilter.SelectedItem) -Managed ([string]$Page.Controls.ManagedFilter.SelectedItem) `
                -Search $term)
        } catch { $Page.Status.Text = $_.Exception.Message; $Page.Table.ItemsSource = @(); Update-EntraCleanupSelection $Page; return }
        $Page.Table.ItemsSource = $visible
        $Page.Count.Text = "$($visible.Count) shown / $($Page.Results.Count) results"
        $Page.Export.IsEnabled = $Page.Results.Count -gt 0
        Update-EntraCleanupSelection $Page
        return
    }
    $visible = @($Page.Results | Where-Object {
        if (-not $term) { $true } else { ($_.PSObject.Properties.Value -join ' ').IndexOf($term, [StringComparison]::OrdinalIgnoreCase) -ge 0 }
    })
    $Page.Table.ItemsSource = $visible
    $Page.Count.Text = "$($visible.Count) shown / $($Page.Results.Count) results"
    $Page.Export.IsEnabled = $Page.Results.Count -gt 0
    if ($Page.Id -eq 'Oath') { Update-EntraOathSelection $Page }
}

function Update-EntraOathSelection {
    param($Page)
    if (-not $Page.ContainsKey('OathSelectAll')) { return }
    $visible = @($Page.Table.ItemsSource | Where-Object { $_.PSObject.Properties['Include'] })
    $selected = @($visible | Where-Object Include)
    $Page.OathSelectionMixed = $selected.Count -gt 0 -and $selected.Count -lt $visible.Count
    $Page.OathSelectAll.IsEnabled = $Page.Table.IsEnabled -and $Page.Table.Columns[0].Visibility -eq 'Visible' -and $visible.Count -gt 0
    $Page.OathSelectAll.IsChecked = if ($Page.OathSelectionMixed) { $null } else { $selected.Count -gt 0 }
}

function Update-EntraOathInventorySelection {
    param($Page)
    if (-not $Page.ContainsKey('AssignToken')) { return }
    $row = $Page.Table.SelectedItem
    $user = $Page.Controls.TargetUser.Text.Trim()
    $Page.AssignToken.IsEnabled = $Page.Table.IsEnabled -and $Page.Form.IsEnabled -and $Page.Available -and
        $script:ConnectedTenant -and $Page.InventoryTenant -eq $script:ConnectedTenant -and
        $row -and $row.Status -eq 'available' -and -not $row.IsAssigned -and
        $user -match '^[^@\s/\\]+@[^@\s/\\]+$'
    $Page.DeleteToken.IsEnabled = $Page.Table.IsEnabled -and $Page.Form.IsEnabled -and $Page.Available -and
        $script:ConnectedTenant -and $Page.InventoryTenant -eq $script:ConnectedTenant -and
        $row -and $row.Status -eq 'available' -and -not $row.IsAssigned
}

function Get-EntraOathInventoryDeletion {
    param($Page)
    $row = $Page.Table.SelectedItem
    if (-not $script:ConnectedTenant -or $Page.InventoryTenant -ne $script:ConnectedTenant) {
        throw 'Load the inventory in the connected tenant before deleting a token.'
    }
    if (-not $row -or -not $Page.Results.Contains($row) -or $row.Status -ne 'available' -or $row.IsAssigned) {
        throw 'Select one available, unassigned token. Assigned tokens must be unassigned first.'
    }
    return @{
        Parameters=@{ Action='Delete'; TokenId=$row.TokenId; ExpectedSerialNumber=$row.SerialNumber; ExpectedTenantId=$script:ConnectedTenant; SkipGraphConnect=$true; PassThru=$true; Confirm=$false }
        Summary="Permanently delete unassigned token $($row.SerialNumber) from the tenant? This cannot be undone."
        Preview=$false
    }
}

function Get-EntraOathInventoryAssignment {
    param($Page)
    $row = $Page.Table.SelectedItem
    $user = $Page.Controls.TargetUser.Text.Trim()
    if (-not $script:ConnectedTenant -or $Page.InventoryTenant -ne $script:ConnectedTenant) {
        throw 'Load the inventory in the connected tenant before assigning a token.'
    }
    if (-not $row -or -not $Page.Results.Contains($row) -or $row.Status -ne 'available' -or $row.IsAssigned) {
        throw 'Select one available, unassigned token.'
    }
    if ($user -notmatch '^[^@\s/\\]+@[^@\s/\\]+$') { throw 'Enter a valid user principal name.' }
    return @{
        Parameters=@{ Action='Assign'; TokenId=$row.TokenId; ExpectedSerialNumber=$row.SerialNumber; UserPrincipalName=$user; ExpectedTenantId=$script:ConnectedTenant; SkipGraphConnect=$true; PassThru=$true; Confirm=$false }
        Summary="Assign token $($row.SerialNumber) to ${user}? The user must activate it before sign-in."
        Preview=$false
    }
}

function Select-EntraCleanupRows {
    param([array]$Rows, [string]$Name, [string]$JoinType = 'All', [string]$Managed = 'All',
        [string]$Search)
    foreach ($row in $Rows) {
        if ($Name -and $row.'Device Name'.IndexOf($Name.Trim(),[StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        if ($JoinType -and $JoinType -ne 'All' -and $row.'Join Type' -ne $JoinType) { continue }
        if ($Managed -and $Managed -ne 'All' -and $row.'Intune managed' -ne $Managed) { continue }
        if ($Search -and ($row.'Device Name',$row.'Join Type',$row.Enabled,$row.'Intune managed',$row.'Device ID',$row.Status -join ' ').IndexOf($Search,[StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        $row
    }
}

function Get-EntraCleanupEligibleRows {
    param($Page)
    if (-not $script:ConnectedTenant) { return }
    foreach ($row in $Page.Table.ItemsSource) {
        if ($row.CanDelete -and $row.TenantId -eq $script:ConnectedTenant -and $row.Status -ne 'Deleted') { $row }
    }
}

function Get-EntraCleanupSelection {
    param($Page)
    $eligible = [Collections.Generic.HashSet[object]]::new()
    foreach ($row in (Get-EntraCleanupEligibleRows $Page)) { [void]$eligible.Add($row) }
    @($Page.Table.SelectedItems | Where-Object { $eligible.Contains($_) })
}

function Get-EntraCleanupDisableSelection {
    param($Page)
    @(Get-EntraCleanupSelection $Page | Where-Object { $_.Enabled -ne 'No' })
}

function Update-EntraCleanupSelection {
    param($Page)
    if (-not $Page.ContainsKey('DeleteSelected')) { return }
    $selected = @(Get-EntraCleanupSelection $Page)
    $Page.DeleteSelected.IsEnabled = -not $script:Job -and $selected.Count -gt 0
    $Page.DeleteSelected.ToolTip = "Delete or preview $($selected.Count) selected eligible device(s)"
    if ($Page.ContainsKey('DisableSelected')) {
        $disable = @(Get-EntraCleanupDisableSelection $Page)
        $Page.DisableSelected.IsEnabled = -not $script:Job -and $disable.Count -gt 0
        $Page.DisableSelected.ToolTip = "Disable or preview $($disable.Count) selected enabled device(s)"
    }
    if ($Page.ContainsKey('SelectAll')) {
        $eligible = @(Get-EntraCleanupEligibleRows $Page)
        $Page.SelectAll.IsEnabled = -not $script:Job -and $eligible.Count -gt $selected.Count
        $Page.SelectAll.ToolTip = "Select all visible eligible devices ($($eligible.Count) available)"
    }
    if ($Page.ContainsKey('ClearSelection')) {
        $Page.ClearSelection.IsEnabled = -not $script:Job -and $Page.Table.SelectedItems.Count -gt 0
        $Page.ClearSelection.ToolTip = "Clear selection ($($Page.Table.SelectedItems.Count) selected)"
    }
}

function Get-EntraCleanupDeletionInvocation {
    param($Page)
    $selected = @(Get-EntraCleanupSelection $Page)
    if (-not $selected.Count -or -not $script:ConnectedTenant) { throw 'Select eligible devices in the currently connected tenant.' }
    $preview = [bool]$Page.Controls.Preview.IsChecked
    if (-not $preview -and -not $Page.Controls.Acknowledge.IsChecked) { throw 'Acknowledge remaining cloud Entra deletion before deleting.' }
    $deviceLabel = if ($selected.Count -eq 1) { 'device' } else { 'devices' }
    $summary = "Delete $($selected.Count) selected ${deviceLabel}?`n`nLinked Intune records and Autopilot registrations will also be deleted. Inactivity is not rechecked before deletion; Entra-only results may have recent Intune sync activity."
    return @{
        Parameters = @{ Action='Delete'; Device=$selected; ExpectedTenantId=$script:ConnectedTenant; AcknowledgeCloudDeletion=$true; SkipGraphConnect=$true; PassThru=$true; WhatIf=$preview; Confirm=$false }
        Preview = $preview
        Summary = $summary
    }
}

function Get-EntraCleanupDisableInvocation {
    param($Page)
    $selected = @(Get-EntraCleanupDisableSelection $Page)
    if (-not $selected.Count -or -not $script:ConnectedTenant) { throw 'Select enabled eligible devices in the currently connected tenant.' }
    $preview = [bool]$Page.Controls.Preview.IsChecked
    $deviceLabel = if ($selected.Count -eq 1) { 'device' } else { 'devices' }
    return @{
        Parameters = @{ Action='Disable'; Device=$selected; ExpectedTenantId=$script:ConnectedTenant; SkipGraphConnect=$true; PassThru=$true; WhatIf=$preview; Confirm=$false }
        Preview = $preview
        Summary = "Disable $($selected.Count) selected ${deviceLabel} in Entra? Users can no longer authenticate with the device until it is re-enabled. Inactivity is not rechecked; Entra-only results may have recent Intune sync activity."
    }
}

function Get-EntraConfirmationMessage {
    param($Page, [hashtable]$Invocation)
    if ($Page.Id -eq 'DeviceCleanup' -and $Invocation.Parameters['Action'] -eq 'Delete') {
        return $Invocation.Summary
    }
    return "$($Invocation.Summary)`n`nTenant: $script:ConnectedTenant`nChanges take effect immediately. Continue?"
}

function Update-EntraLayout {
    param($Page)
    if ($Page.Layout.ActualHeight -gt 0) {
        if ($Page.CompactForm) {
            if ($Page.Activity.IsExpanded) {
                $footerChrome = $Page.Footer.ActualHeight - $Page.Log.ActualHeight
                $available = $Page.Layout.ActualHeight - $Page.Form.DesiredSize.Height - $Page.Actions.ActualHeight - $Page.ResultsBar.ActualHeight - $Page.Table.MinHeight - $footerChrome - 4
                $Page.Log.Height = [Math]::Max(24,[Math]::Min(150,[Math]::Floor($available)))
            }
        } else {
            $available = $Page.Layout.ActualHeight - $Page.Footer.ActualHeight - $Page.Actions.ActualHeight - $Page.ResultsBar.ActualHeight - 125
            $Page.FormScroll.MaxHeight = [Math]::Max(70,[Math]::Min(285,$available))
        }
    }
}

function Update-EntraRunAvailability {
    param($Page, [bool]$Busy = [bool]$script:Job)
    $hasInput = $true
    if ($Page.Id -eq 'Oath') {
        $hasInput = [bool]$Page.OathPreviewReady
        if ($Page.ContainsKey('PreviewTokens')) { $Page.PreviewTokens.IsEnabled = -not $Busy -and $Page.Form.IsEnabled -and $Page.Available }
    } elseif ($Page.Id -eq 'PrimaryPC') {
        $sourceFields = @{ 'Group name'='GroupName'; 'Group ID'='GroupId'; 'User CSV'='CsvPath'; 'User UPNs'='UserPrincipalName' }
        $selectedField = $sourceFields[[string]$Page.Controls.Source.SelectedItem]
        $hasInput = $selectedField -and -not [string]::IsNullOrWhiteSpace($Page.Controls[$selectedField].Text)
    } elseif ($Page.Id -eq 'ExportMembers') {
        $hasInput = -not [string]::IsNullOrWhiteSpace($Page.Controls.GroupNameOrId.Text)
    } elseif ($Page.Id -eq 'BitLocker') {
        switch ([string]$Page.Controls.Source.SelectedItem) {
            'All devices' { $hasInput = $true }
            'Device names' { $hasInput = @(Get-EntraLines $Page.Controls.DeviceName.Text).Count -gt 0 }
            'CSV file' { $hasInput = -not [string]::IsNullOrWhiteSpace($Page.Controls.CsvPath.Text) }
            'Entra group' { $hasInput = -not [string]::IsNullOrWhiteSpace($Page.Controls.GroupNameOrId.Text) }
            default { $hasInput = $false }
        }
    }
    $Page.Run.IsEnabled = -not $Busy -and $Page.Form.IsEnabled -and $Page.Available -and $hasInput
}

function Set-EntraBusy {
    param([bool]$Busy)
    $script:OathGroup.Tabs.Tag = if ($Busy) { 'Busy' } else { 'Ready' }
    foreach ($page in $script:Pages) {
        $page.Form.IsEnabled = -not $Busy
        Update-EntraRunAvailability -Page $page -Busy $Busy
        $page.Reset.IsEnabled = -not $Busy
        $page.Stop.IsEnabled = $Busy -and $script:Job -and $script:Job.Page -eq $page
        if ($page.Id -eq 'DeviceCleanup') {
            $page.Filter.IsEnabled = -not $Busy
            $page.Table.IsEnabled = -not $Busy
            Update-EntraCleanupSelection $page
        } elseif ($page.Id -eq 'Oath') {
            $page.Filter.IsEnabled = -not $Busy
            $page.Table.IsEnabled = -not $Busy
            Update-EntraOathSelection $page
        } elseif ($page.Id -eq 'OathInventory') {
            $page.Filter.IsEnabled = -not $Busy
            $page.Table.IsEnabled = -not $Busy
            Update-EntraOathInventorySelection $page
        }
    }
    $script:Window.FindName('ConnectButton').IsEnabled = -not $Busy
    $script:Window.FindName('DisconnectButton').IsEnabled = -not $Busy -and [bool]$script:ConnectedTenant
}

function Set-EntraConnectionState {
    param([bool]$Connected, [string]$Account, [string]$Tenant, [string]$StatusText, [string]$Detail)
    $script:ConnectedTenant = if ($Connected) { $Tenant } else { '' }
    $connectionLabel = if ($StatusText) { $StatusText } elseif ($Connected) { 'Connected' } else { 'Not connected' }
    if ($Connected -and $script:RequestedTenant -and $Tenant -ne $script:RequestedTenant) {
        $Detail = "The Graph session belongs to a different tenant than requested ($script:RequestedTenant). Sign out and reconnect before continuing."
    }
    $connectionText = $script:Window.FindName('ConnectionText')
    $connectionText.Text = $connectionLabel
    $connectionText.ToolTip = if ($Detail) { $Detail } else { $connectionLabel }
    $accountText = $script:Window.FindName('AccountText')
    $accountText.Text = if ($Connected) { $Account } else { '' }
    $accountText.ToolTip = $accountText.Text
    $tenantText = $script:Window.FindName('TenantText')
    $tenantText.Text = if ($Connected) { $Tenant } else { '' }
    $tenantText.ToolTip = $tenantText.Text
    $statusLight = $script:Window.FindName('ConnectionStatusLight')
    $statusLight.SetResourceReference([Windows.Shapes.Shape]::FillProperty, $(if ($Connected) { 'SuccessBrush' } else { 'ErrorBrush' }))
    $statusLight.ToolTip = $connectionText.ToolTip
    $script:Window.FindName('DisconnectButton').IsEnabled = -not $script:Job -and [bool]$script:ConnectedTenant
    foreach ($page in $script:Pages) {
        if ($page.Id -eq 'OathInventory') { Update-EntraOathInventorySelection $page }
    }
}

function Initialize-EntraConnection {
    $page = Get-EntraCurrentPage
    try {
        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
        $context = Get-MgContext -ErrorAction Stop
        if ($context) {
            Set-EntraConnectionState -Connected $true -Account $context.Account -Tenant $context.TenantId
        } else { Set-EntraConnectionState -Connected $false }
        if ($context -and $script:RequestedTenant -and $context.TenantId -ne $script:RequestedTenant) {
            Write-EntraActivity $page $script:Window.FindName('ConnectionText').ToolTip 'WARN'
        }
    } catch {
        $message = "Unable to check the Microsoft Graph connection: $($_.Exception.Message)"
        Set-EntraConnectionState -Connected $false -StatusText 'Connection check failed' -Detail $message
        Write-EntraActivity $page $message 'ERROR'
    }
}

function Disconnect-ToolboxStartupGraph {
    if (-not (Get-Module -Name Microsoft.Graph.Authentication) -and
        -not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) { return }
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    if (Get-MgContext -ErrorAction Stop) {
        Disconnect-MgGraph -ErrorAction Stop | Out-Null
        if (Get-MgContext -ErrorAction Stop) { throw 'The Microsoft Graph context is still active after disconnecting.' }
    }
}

$workerPath = Join-Path $PSScriptRoot 'Shared\Invoke-EntraToolboxOperation.ps1'
if (-not (Test-Path -LiteralPath $workerPath -PathType Leaf)) { throw "Shared worker script not found: $workerPath" }
$script:WorkerSource = Get-Content -LiteralPath $workerPath -Raw

function Start-EntraOperation {
    param($Page, [string]$Kind = 'Run', [hashtable]$PreparedInvocation)
    if ($script:Job) { return }
    try {
        $invocation = @{ Parameters=@{}; Summary=''; Preview=$false }
        if ($Kind -eq 'OathPreview' -and $Page.Id -eq 'Oath' -and $PreparedInvocation) {
            $invocation = $PreparedInvocation
        } elseif ($Kind -eq 'Run') {
            if ($PreparedInvocation -and $Page.Id -in @('DeviceCleanup','OathInventory')) { $invocation = $PreparedInvocation }
            else { $invocation = Get-EntraInvocation $Page }
        }
        else {
            if ($Page.Id -eq 'Members') { $invocation.Parameters.MemberType = [string]$Page.Controls.MemberType.SelectedItem }
            if ($Page.Id -eq 'PrimaryPC') {
                $invocation.Parameters.DeviceSource = (Get-PrimaryPCSelection $Page.Controls.DeviceMode.SelectedItem).DeviceSource
                $invocation.Parameters.SignInFallback = [bool]$Page.Controls.SignInFallback.IsChecked
                $invocation.Parameters.OnlyIntuneDevices = [bool]$Page.Controls.OnlyIntuneDevices.IsChecked
            }
        }
        $requirements = Get-EntraRequirements -Page $Page -Parameters $invocation.Parameters
        if ($Kind -eq 'Disconnect') { $requirements = @{ Modules=@('Microsoft.Graph.Authentication'); Scopes=@() } }
        if ($Kind -ne 'OathPreview') {
            foreach ($module in $requirements.Modules) {
                if (-not (Get-Module -ListAvailable -Name $module)) { throw "Missing module. Run: Install-Module $module -Scope CurrentUser" }
            }
        }
        if ($Kind -eq 'Run') {
            if (-not (Test-Path -LiteralPath $Page.Path -PathType Leaf)) { throw "Script not found: $($Page.Path)" }
            if ($invocation.Summary -and -not $invocation.Preview) {
                $message = Get-EntraConfirmationMessage -Page $Page -Invocation $invocation
                if (-not $script:ConnectedTenant) { throw 'Sign in before starting a write operation so the target tenant can be confirmed.' }
                if ([Windows.MessageBox]::Show($script:Window,$message,'Confirm Entra changes','YesNo','Warning') -ne 'Yes') { return }
            }
            if ($invocation.Parameters['OutputPath'] -and (Test-Path -LiteralPath $invocation.Parameters['OutputPath'])) {
                if ([Windows.MessageBox]::Show($script:Window,'Replace the existing output CSV?','Confirm overwrite','YesNo','Question') -ne 'Yes') { return }
            }
        }
        if (-not $script:Runspace) {
            $script:Runspace = [Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
            $script:Runspace.ApartmentState = 'STA'
            # A reused STA worker thread can deadlock Runspace.Dispose() on PowerShell 7 when the window closes.
            $script:Runspace.ThreadOptions = 'UseNewThread'
            $script:Runspace.Open()
        }
        $powershell = [Management.Automation.PowerShell]::Create()
        $powershell.Runspace = $script:Runspace
        $queue = [Collections.Concurrent.ConcurrentQueue[object]]::new()
        $state = [hashtable]::Synchronized(@{ Fatal=''; Account=''; Tenant=''; Connected=$null })
        [void]$powershell.AddScript($script:WorkerSource).AddArgument($Page.Path).AddArgument($invocation.Parameters).AddArgument($requirements.Modules).AddArgument($requirements.Scopes).AddArgument($Kind).AddArgument($script:ConnectedTenant).AddArgument($script:RequestedTenant).AddArgument($queue).AddArgument($state)
        if (($Kind -eq 'Run' -and $invocation.Parameters['Action'] -notin @('Delete','Disable','Assign')) -or $Kind -eq 'OathPreview') {
            $Page.Results.Clear(); $Page.Filter.Text = ''; $Page.LastOutput = $null
            $Page.OpenOutput.IsEnabled = $false
            Update-EntraResults $Page
        }
        if ($Kind -eq 'Run' -and $Page.Id -eq 'OathInventory') { $Page.InventoryTenant = '' }
        $handle = $powershell.BeginInvoke()
        $script:Job = @{ PowerShell=$powershell; Handle=$handle; Queue=$queue; State=$state; Page=$Page; Kind=$Kind; Parameters=$invocation.Parameters; Index=@{ Information=0; Warning=0; Error=0; Verbose=0; Progress=0 }; Counts=@{ Processed=0; Success=0; Failed=0; Skipped=0; Preview=0; Other=0 }; ActivityEntries=[Collections.Generic.List[object]]::new(); ExecutionErrors=0; HadWarnings=$false; HadErrors=$false; Cancelled=$false; StopHandle=$null; Clock=[Diagnostics.Stopwatch]::StartNew(); LastRefresh=0; ResultsDirty=$false }
        $Page.Progress.IsIndeterminate = $true
        $Page.Status.Text = if ($Kind -eq 'Connect') { 'Signing in...' } elseif ($Kind -eq 'Disconnect') { 'Signing out...' } elseif ($Kind -eq 'OathPreview') { 'Previewing...' } else { 'Running...' }
        Add-EntraRunSummaryEntry $script:Job 'INFO' "$Kind started."
        Write-EntraActivity $Page "$Kind started."
        Set-EntraBusy $true
        $script:Timer.Start()
    } catch { Write-EntraActivity $Page $_.Exception.Message 'ERROR'; $Page.Status.Text = 'Not started' }
}

function Stop-EntraOperation {
    if ($script:Job -and -not $script:Job.Cancelled) {
        $script:Job.Cancelled = $true
        $script:Job.Page.Status.Text = 'Stopping; completed changes are not undone...'
        $script:Job.StopHandle = $script:Job.PowerShell.BeginStop($null,$null)
    }
}

function Receive-EntraOperation {
    $job = $script:Job
    if (-not $job) { return }
    foreach ($streamName in @('Information','Warning','Error','Verbose','Progress')) {
        $stream = $job.PowerShell.Streams.$streamName
        $limit = [Math]::Min($stream.Count, $job.Index[$streamName] + 150)
        while ($job.Index[$streamName] -lt $limit) {
            $record = $stream[$job.Index[$streamName]]
            $job.Index[$streamName]++
            if ($streamName -eq 'Progress') { $job.Page.Status.Text = "$($record.Activity): $($record.StatusDescription)"; continue }
            if ($streamName -eq 'Error') { $job.ExecutionErrors++ }
            $level = switch ($streamName) { 'Error' { 'ERROR'; $job.HadErrors=$true } 'Warning' { 'WARN'; $job.HadWarnings=$true } 'Verbose' { 'DETAIL' } default { 'INFO' } }
            Add-EntraRunSummaryEntry $job $level ([string]$record)
            Write-EntraActivity $job.Page ([string]$record) $level
        }
    }
    $result = $null
    $received = 0
    while ($received -lt 150 -and $job.Queue.TryDequeue([ref]$result)) {
        $received++
        if ($job.Kind -eq 'Run') {
            $job.Counts.Processed++
            $job.Counts[(Get-EntraOutcomeCategory $result)]++
        }
        if ($job.Page.Id -eq 'OathInventory' -and $job.Parameters['Action'] -in @('Assign','Delete')) {
            for ($index = 0; $index -lt $job.Page.Results.Count; $index++) {
                if ($job.Page.Results[$index].TokenId -eq $result.TokenId) { $job.Page.Results[$index] = $result; break }
            }
        } elseif ($job.Page.Id -eq 'DeviceCleanup' -and $job.Parameters['Action'] -in @('Delete','Disable')) {
            for ($index = 0; $index -lt $job.Page.Results.Count; $index++) {
                if ($job.Page.Results[$index].ObjectId -eq $result.ObjectId) { $job.Page.Results[$index] = $result; break }
            }
        } else { [void]$job.Page.Results.Add($result) }
        $outcome = @($result.PSObject.Properties | Where-Object { $_.Name -in @('Status','Membership','ResolutionStatus','LookupError') } | ForEach-Object { [string]$_.Value }) -join ' '
        if ($outcome -match '(?i)fail|not found|missing') {
            $job.HadWarnings=$true
            $warningMessage = Format-EntraResultWarning $result
            Add-EntraRunSummaryEntry $job 'WARN' $warningMessage
            Write-EntraActivity $job.Page $warningMessage 'WARN'
        }
    }
    if ($received) { $job.ResultsDirty = $true }
    if ($job.ResultsDirty -and ($job.Page.Id -ne 'DeviceCleanup' -or $job.Clock.Elapsed.TotalSeconds -ge ($job.LastRefresh + 2) -or ($job.Handle.IsCompleted -and $job.Queue.IsEmpty))) {
        Update-EntraResults $job.Page
        $job.ResultsDirty = $false
        $job.LastRefresh = $job.Clock.Elapsed.TotalSeconds
    }
    if (-not $job.Handle.IsCompleted -or -not $job.Queue.IsEmpty) { return }
    foreach ($streamName in @('Information','Warning','Error','Verbose','Progress')) { if ($job.Index[$streamName] -lt $job.PowerShell.Streams.$streamName.Count) { return } }
    $script:Timer.Stop()
    try { [void]$job.PowerShell.EndInvoke($job.Handle) } catch { if (-not $job.Cancelled) { $job.ExecutionErrors++; $job.HadErrors=$true; Add-EntraRunSummaryEntry $job 'ERROR' $_.Exception.Message; Write-EntraActivity $job.Page $_.Exception.Message 'ERROR' } }
    if ($job.StopHandle) { try { $job.PowerShell.EndStop($job.StopHandle) } catch { } }
    $job.PowerShell.Dispose()
    if ($null -ne $job.State.Connected) {
        Set-EntraConnectionState -Connected $job.State.Connected -Account $job.State.Account -Tenant $job.State.Tenant
    }
    if ($job.Page.Id -eq 'Oath' -and $job.Kind -eq 'OathPreview' -and -not $job.Cancelled -and
        ($job.Page.Results.Count -eq 0 -or @($job.Page.Results | Where-Object { $_.Status -ne 'Ready' }).Count -gt 0)) { $job.HadWarnings = $true }
    $status = if ($job.Cancelled) { 'Stopped; partial changes may remain' } elseif ($job.State.Fatal -or $job.HadErrors) { 'Finished with errors' } elseif ($job.HadWarnings) { 'Finished with warnings' } else { 'Completed' }
    $level = if ($job.State.Fatal -or $job.HadErrors) { 'ERROR' } elseif ($job.HadWarnings -or $job.Cancelled) { 'WARN' } else { 'OK' }
    $job.Page.Status.Text = $status
    $job.Page.Progress.IsIndeterminate = $false
    Write-EntraActivity $job.Page $status $level
    if ($job.Page.Id -eq 'DeviceCleanup' -and $job.Kind -eq 'Run') {
        Write-EntraActivity $job.Page ("Cleanup processing and GUI loading: {0} result(s) in {1} seconds." -f $job.Counts.Processed, [Math]::Round($job.Clock.Elapsed.TotalSeconds, 1))
    }
    if ($job.Kind -eq 'Run' -and $job.Parameters['OutputPath'] -and (Test-Path -LiteralPath $job.Parameters['OutputPath'] -PathType Leaf) -and -not $job.State.Fatal -and -not $job.Cancelled) {
        $job.Page.LastOutput = $job.Parameters['OutputPath']; $job.Page.OpenOutput.IsEnabled = $true
    }
    if ($job.Kind -eq 'Run') {
        $summary = Format-EntraRunSummary $job
        $summaryLevel = if ($job.Counts.Failed -or $job.ExecutionErrors -or $job.Cancelled) { 'WARN' } else { 'INFO' }
        Write-EntraActivity $job.Page $summary $summaryLevel
    }
    if ($job.Page.Id -eq 'Oath' -and $job.Kind -eq 'OathPreview') {
        $job.Page.OathPreviewReady = -not $job.Cancelled -and -not $job.State.Fatal -and -not $job.HadErrors -and
            $job.Page.Results.Count -gt 0 -and @($job.Page.Results | Where-Object { $_.Status -ne 'Ready' }).Count -eq 0
        if (-not $job.Page.OathPreviewReady -and -not $job.Cancelled) {
            $job.Page.Status.Text = 'Preview invalid; correct the input before uploading.'
        }
    } elseif ($job.Page.Id -eq 'Oath' -and $job.Kind -eq 'Run') {
        $job.Page.OathPreviewReady = $false
        $job.Page.OathArguments = $null
        $job.Page.Table.Columns[0].Visibility = 'Collapsed'
    } elseif ($job.Page.Id -eq 'OathInventory' -and $job.Kind -eq 'Run') {
        if ($job.Parameters['Action'] -eq 'List' -and -not $job.Cancelled -and -not $job.State.Fatal -and -not $job.HadErrors) {
            $job.Page.InventoryTenant = $job.State.Tenant
        } elseif ($job.Parameters['Action'] -eq 'Assign') {
            Write-EntraActivity $job.Page 'Reload the inventory before another assignment. Assigned tokens require user activation.' 'INFO'
        } elseif ($job.Parameters['Action'] -eq 'Delete') {
            Write-EntraActivity $job.Page 'Reload the inventory before another token change.' 'INFO'
        }
    }
    $script:Job = $null
    Set-EntraBusy $false
    if ($script:CloseRequested) { $script:Window.Close() }
}

function Add-EntraPage {
    param([string]$Id, [string]$Title, [string]$Description, [string]$RelativePath, [string[]]$Modules, [string[]]$Scopes, [hashtable]$Group, [string]$TabLabel,
        [Parameter(Mandatory)][ValidateSet('User-Device Affinity','Groups','Users','Devices')][string]$Section)
    $page = @{ Id=$Id; Title=$Title; Description=$Description; Path=(Join-Path $script:EntraRoot $RelativePath); Modules=$Modules; Scopes=$Scopes; Controls=@{}; Fields=@{}; Defaults=@{}; Results=[Collections.Generic.List[object]]::new(); LastOutput=$null; Available=$true }
    $page.CompactForm = $Id -in @('Members','PrimaryPC','Attributes')
    $layout = [Windows.Controls.Grid]::new()
    foreach ($height in @('Auto','Auto','Auto','*','Auto')) { $row = [Windows.Controls.RowDefinition]::new(); $row.Height = [Windows.GridLengthConverter]::new().ConvertFromString($height); [void]$layout.RowDefinitions.Add($row) }
    $formScroll = [Windows.Controls.ScrollViewer]::new(); $formScroll.MaxHeight = 285; $formScroll.VerticalScrollBarVisibility = 'Auto'
    $page.FormScroll = $formScroll
    $page.Layout = $layout
    $page.Form = [Windows.Controls.WrapPanel]::new(); $page.Form.Orientation = 'Horizontal'
    if ($page.CompactForm) {
        $formScroll.MaxHeight = [double]::PositiveInfinity
        $page.Form.Tag = $page
        $page.Form.Add_SizeChanged({ param($sender,$eventArgs) Update-EntraLayout $sender.Tag })
    }
    $formScroll.Content = $page.Form; [void]$layout.Children.Add($formScroll)
    $actions = [Windows.Controls.StackPanel]::new(); $actions.Orientation = 'Horizontal'; $actions.Margin = [Windows.Thickness]::new(0,5,0,12)
    if ($page.CompactForm) { $actions.Margin = [Windows.Thickness]::new(0,5,0,4) }
    $page.Run = New-EntraButton -Text 'Run' -Tip "Run $Title" -Primary
    $page.Stop = New-EntraButton -Tip 'Stop operation; completed changes are not undone' -Glyph ([string][char]0xE71A); $page.Stop.IsEnabled = $false
    $page.Reset = New-EntraButton -Tip 'Reset parameters and results' -Glyph ([string][char]0xE72C)
    $page.OpenOutput = New-EntraButton -Tip 'Open generated CSV' -Glyph ([string][char]0xE8A5); $page.OpenOutput.IsEnabled = $false
    foreach ($button in @($page.Run,$page.Stop,$page.Reset,$page.OpenOutput)) { [void]$actions.Children.Add($button) }
    $page.Status = [Windows.Controls.TextBlock]::new(); $page.Status.Text = 'Ready'; $page.Status.VerticalAlignment = 'Center'; $page.Status.TextWrapping = 'Wrap'; $page.Status.MaxWidth = 340
    [void]$actions.Children.Add($page.Status)
    [Windows.Controls.Grid]::SetRow($actions,1); [void]$layout.Children.Add($actions)
    $resultsBar = [Windows.Controls.Grid]::new(); $resultsBar.Margin = [Windows.Thickness]::new(0,0,0,8)
    foreach ($width in @('*','Auto','Auto')) { $column = [Windows.Controls.ColumnDefinition]::new(); $column.Width = [Windows.GridLengthConverter]::new().ConvertFromString($width); [void]$resultsBar.ColumnDefinitions.Add($column) }
    $page.Filter = [Windows.Controls.TextBox]::new(); $page.Filter.ToolTip = 'Filter result rows'; $page.Filter.MaxWidth = 350; $page.Filter.HorizontalAlignment = 'Left'; $page.Filter.MinWidth = 200
    $page.Count = [Windows.Controls.TextBlock]::new(); $page.Count.VerticalAlignment = 'Center'; $page.Count.Margin = [Windows.Thickness]::new(12,0,12,0)
    $page.Export = New-EntraButton -Tip 'Export result rows to CSV' -Glyph ([string][char]0xE74E); $page.Export.IsEnabled = $false
    [Windows.Controls.Grid]::SetColumn($page.Count,1); [Windows.Controls.Grid]::SetColumn($page.Export,2)
    foreach ($control in @($page.Filter,$page.Count,$page.Export)) { [void]$resultsBar.Children.Add($control) }
    [Windows.Controls.Grid]::SetRow($resultsBar,2); [void]$layout.Children.Add($resultsBar)
    $page.Table = [Windows.Controls.DataGrid]::new(); $page.Table.MinHeight = 100
    if ($page.CompactForm) { $page.Table.MinHeight = 80 }
    $page.Table.Add_AutoGeneratingColumn({
        param($sender,$eventArgs)
        $eventArgs.Column.MaxWidth = 420; $eventArgs.Column.MinWidth = 110
        if ($eventArgs.Column -is [Windows.Controls.DataGridTextColumn]) {
            if ($sender.Tag -eq 'BitLocker' -and $eventArgs.PropertyName -in @('NewestKeyCreatedDateTime','EntraLastSignInDateTime')) {
                $eventArgs.Column.Binding.StringFormat = 'yyyy-MM-dd HH:mm:ss'
                $eventArgs.Column.Binding.ConverterCulture = [Globalization.CultureInfo]::InvariantCulture
                $eventArgs.Column.Header = "$($eventArgs.PropertyName) (UTC)"
            }
            $textStyle = [Windows.Style]::new([Windows.Controls.TextBlock])
            [void]$textStyle.Setters.Add([Windows.Setter]::new([Windows.FrameworkElement]::MarginProperty,[Windows.Thickness]::new(7,5,7,5)))
            [void]$textStyle.Setters.Add([Windows.Setter]::new([Windows.Controls.TextBlock]::TextTrimmingProperty,[Windows.TextTrimming]::CharacterEllipsis))
            [void]$textStyle.Setters.Add([Windows.Setter]::new([Windows.FrameworkElement]::ToolTipProperty,[Windows.Data.Binding]::new($eventArgs.PropertyName)))
            $eventArgs.Column.ElementStyle = $textStyle
        }
    })
    [Windows.Controls.Grid]::SetRow($page.Table,3); [void]$layout.Children.Add($page.Table)
    $page.Activity = [Windows.Controls.Expander]::new(); $page.Activity.Margin = [Windows.Thickness]::new(0,10,0,0); $page.Activity.SetResourceReference([Windows.Controls.Control]::ForegroundProperty,'TextBrush')
    $header = [Windows.Controls.StackPanel]::new(); $header.Orientation = 'Horizontal'
    $activityLabel = [Windows.Controls.TextBlock]::new(); $activityLabel.Text = 'Activity'; $activityLabel.FontWeight = 'SemiBold'; $activityLabel.Margin = [Windows.Thickness]::new(0,0,12,0)
    $page.ActivitySummary = [Windows.Controls.TextBlock]::new(); $page.ActivitySummary.Text = 'Ready'; $page.ActivitySummary.MaxWidth = 540; $page.ActivitySummary.TextTrimming = 'CharacterEllipsis'
    [void]$header.Children.Add($activityLabel); [void]$header.Children.Add($page.ActivitySummary); $page.Activity.Header = $header
    $logLayout = [Windows.Controls.DockPanel]::new()
    $logActions = [Windows.Controls.StackPanel]::new(); $logActions.Orientation = 'Horizontal'; $logActions.Margin = [Windows.Thickness]::new(0,6,0,6)
    if ($page.CompactForm) { $logActions.Margin = [Windows.Thickness]::new(0,3,0,3) }
    $clear = New-EntraButton -Tip 'Clear activity log' -Glyph ([string][char]0xE74D)
    $copy = New-EntraButton -Tip 'Copy activity log' -Glyph ([string][char]0xE8C8)
    $save = New-EntraButton -Tip 'Save activity log' -Glyph ([string][char]0xE74E)
    foreach ($button in @($clear,$copy,$save)) { [void]$logActions.Children.Add($button) }
    [Windows.Controls.DockPanel]::SetDock($logActions,'Top'); [void]$logLayout.Children.Add($logActions)
    $page.Log = [Windows.Controls.RichTextBox]::new(); $page.Log.IsReadOnly = $true; $page.Log.Height = 150; $page.Log.VerticalScrollBarVisibility = 'Auto'; $page.Log.FontFamily = [Windows.Media.FontFamily]::new('Consolas'); $page.Log.FontSize = 11
    $page.Log.SetResourceReference([Windows.Controls.Control]::BackgroundProperty,'InputBgBrush'); $page.Log.SetResourceReference([Windows.Controls.Control]::ForegroundProperty,'TextBrush'); $page.Log.SetResourceReference([Windows.Controls.Control]::BorderBrushProperty,'BorderBrush2')
    [void]$logLayout.Children.Add($page.Log); $page.Activity.Content = $logLayout
    $page.Progress = [Windows.Controls.ProgressBar]::new(); $page.Progress.Height = 3; $page.Progress.BorderThickness = [Windows.Thickness]::new(0); $page.Progress.Margin = [Windows.Thickness]::new(0,8,0,0); $page.Progress.SetResourceReference([Windows.Controls.Control]::ForegroundProperty,'AccentBrush'); $page.Progress.SetResourceReference([Windows.Controls.Control]::BackgroundProperty,'SurfaceBrush')
    $footer = [Windows.Controls.StackPanel]::new(); [void]$footer.Children.Add($page.Activity); [void]$footer.Children.Add($page.Progress)
    $page.Footer = $footer; $page.Actions = $actions; $page.ResultsBar = $resultsBar
    $layout.Tag = $page; $footer.Tag = $page
    $layout.Add_SizeChanged({ param($sender,$eventArgs) Update-EntraLayout $sender.Tag })
    $footer.Add_SizeChanged({ param($sender,$eventArgs) Update-EntraLayout $sender.Tag })
    [Windows.Controls.Grid]::SetRow($footer,4); [void]$layout.Children.Add($footer)
    $tab = [Windows.Controls.TabItem]::new(); $tab.Content = $layout; $tab.Tag = $page
    if ($Group) {
        $tab.Header = $TabLabel; $tab.Style = $script:Window.FindResource('FeatureTabItem')
        [void]$Group.Tabs.Items.Add($tab)
        $page.Navigation = $Group.Navigation
    } else {
        $nav = [Windows.Controls.RadioButton]::new(); $nav.Content = $Title; $nav.GroupName = 'EntraNavigation'; $nav.Style = $script:Window.FindResource('NavItem'); $nav.Tag = $script:PagesHost.Items.Count
        $page.Navigation = $nav
        $nav.Add_Checked({ param($sender,$eventArgs) $script:PagesHost.SelectedIndex = [int]$sender.Tag })
        [void]$script:NavSections[$Section].Children.Add($nav)
        [void]$script:PagesHost.Items.Add($tab)
    }
    $page.Section = $Section
    foreach ($control in @($page.Run,$page.Filter,$page.OpenOutput,$page.Reset,$page.Export,$clear,$copy,$save)) { $control.Tag = $page }
    $page.Run.Add_Click({ param($sender,$eventArgs) Start-EntraOperation $sender.Tag })
    $page.Stop.Add_Click({ Stop-EntraOperation })
    $page.Filter.Add_TextChanged({ param($sender,$eventArgs) Update-EntraResults $sender.Tag })
    $page.OpenOutput.Add_Click({ param($sender,$eventArgs) $page=$sender.Tag; try { if ($page.LastOutput -and (Test-Path -LiteralPath $page.LastOutput -PathType Leaf)) { Start-Process -FilePath $page.LastOutput -ErrorAction Stop } } catch { Write-EntraActivity $page $_.Exception.Message 'ERROR' } })
    $page.Reset.Add_Click({
        param($sender,$eventArgs)
        $page = $sender.Tag
        foreach ($key in $page.Controls.Keys) {
            $control = $page.Controls[$key]
            switch ($page.Defaults[$key].Kind) {
                'Choice' { $control.SelectedIndex=0 }
                'Check' { $control.IsChecked=$false }
                'CheckList' { foreach ($check in $control.Children) { $check.IsChecked=$false }; $control.Tag.Toggle.IsChecked=$false }
                default { $control.Text=$page.Defaults[$key].Value }
            }
        }
        $page.Results.Clear(); $page.Filter.Text=''; $page.LastOutput=$null; $page.OpenOutput.IsEnabled=$false; $page.Status.Text='Ready'
        if ($page.Id -eq 'DeviceCleanup') { $page.Controls.Preview.IsChecked = $true }
        if ($page.Id -eq 'Oath') { $page.OathPreviewReady = $false; $page.OathArguments = $null }
        if ($page.Id -eq 'OathInventory') { $page.InventoryTenant = '' }
        Update-EntraForm $page; Update-EntraResults $page
        if ($page.Id -eq 'OathInventory') { Update-EntraOathInventorySelection $page }
    })
    $page.Export.Add_Click({
        param($sender,$eventArgs)
        $page = $sender.Tag
        $dialog = [Microsoft.Win32.SaveFileDialog]::new(); $dialog.Filter = 'CSV files (*.csv)|*.csv'; $dialog.FileName = "$($page.Id)-Results.csv"
        if ($dialog.ShowDialog($script:Window)) {
            try { Export-EntraResults $page $dialog.FileName; Write-EntraActivity $page "Results exported: $($dialog.FileName)" 'OK' }
            catch { Write-EntraActivity $page $_.Exception.Message 'ERROR' }
        }
    })
    $clear.Add_Click({ param($sender,$eventArgs) $page=$sender.Tag; $page.Log.Document.Blocks.Clear(); $page.ActivitySummary.Text='Log cleared' })
    $copy.Add_Click({ param($sender,$eventArgs) $page=$sender.Tag; try { [Windows.Clipboard]::SetText([Windows.Documents.TextRange]::new($page.Log.Document.ContentStart,$page.Log.Document.ContentEnd).Text) } catch { Write-EntraActivity $page $_.Exception.Message 'ERROR' } })
    $save.Add_Click({
        param($sender,$eventArgs)
        $page = $sender.Tag
        $dialog = [Microsoft.Win32.SaveFileDialog]::new(); $dialog.Filter='Text files (*.txt)|*.txt'; $dialog.FileName="$($page.Id)-Activity.txt"
        if ($dialog.ShowDialog($script:Window)) {
            try { [Windows.Documents.TextRange]::new($page.Log.Document.ContentStart,$page.Log.Document.ContentEnd).Text | Set-Content -LiteralPath $dialog.FileName -Encoding $script:Utf8BomEncoding -ErrorAction Stop }
            catch { Write-EntraActivity $page $_.Exception.Message 'ERROR' }
        }
    })
    [void]$script:Pages.Add($page)
    return $page
}

$members = Add-EntraPage -Id 'Members' -Section 'Groups' -Title 'Add Group Members' -Description 'Add users, devices or groups to an Entra group in bulk, from names/UPNs typed in or a text file. Supports a WhatIf preview before any membership changes.' -RelativePath 'Add-MembersToAADGroup\Add-MembersToEntraGroup.ps1' -Modules @('Microsoft.Graph.Groups') -Scopes @('GroupMember.ReadWrite.All','Group.Read.All','User.Read.All','Device.Read.All')
Add-EntraField $members 'TargetGroupName' 'Target group name'
Add-EntraField $members 'MemberType' 'Member type' 'Choice' @('Groups','Users','Devices')
Add-EntraField $members 'Source' 'Member source' 'Choice' @('Names','Text file')
Add-EntraField $members 'WhatIf' 'WhatIf preview (no membership changes)' 'Check'
Add-EntraField $members 'MemberNames' 'Member names / UPNs' 'Lines' -Tip 'One display name or UPN per line.'
Add-EntraField $members 'MemberFile' 'Member text file' 'File'

$groups = Add-EntraPage -Id 'Groups' -Section 'Groups' -Title 'Create Security Groups' -Description 'Create many Entra security groups from a CSV (name and description) and optionally nest existing groups as members.' -RelativePath 'Create-AADGroups\Create-EntraSecurityGroupsFromCsv.ps1' -Modules @('Microsoft.Graph.Groups') -Scopes @('Group.ReadWrite.All','Directory.ReadWrite.All')
Add-EntraField $groups 'CsvPath' 'Security groups CSV' 'File' -Tip 'Semicolon-delimited: GroupName;Description. Optional: MemberGroup, MemberGroupName, GroupMember or Member.'
$previewButton = New-EntraButton -Text 'Preview CSV' -Tip 'Preview security groups CSV'
$previewButton.Margin = [Windows.Thickness]::new(0,17,0,8); $previewButton.VerticalAlignment = 'Top'
[void]$groups.Form.Children.Add($previewButton)
$previewButton.Add_Click({
    try {
        $rows = @(Read-EntraCsv -Path $groups.Controls.CsvPath.Text.Trim() -Headers @('GroupName','Description') -Delimiter ';')
        $groups.Results.Clear(); foreach ($row in $rows) { [void]$groups.Results.Add($row) }; Update-EntraResults $groups
        $groups.Status.Text = "$($rows.Count) CSV rows previewed"
    } catch { Write-EntraActivity $groups $_.Exception.Message 'ERROR' }
})

$exportMembers = Add-EntraPage -Id 'ExportMembers' -Section 'Groups' -Title 'Export Group Members' -Description 'List the users, devices and groups in an Entra group, optionally including nested group members, then export the results to CSV.' -RelativePath 'Export-EntraGroupMembers\Export-EntraGroupMembers.ps1' -Modules @() -Scopes @('Group.Read.All','GroupMember.Read.All')
Add-EntraField $exportMembers 'GroupNameOrId' 'Entra group name or ID' -Tip 'Must resolve to exactly one Entra group.'
Add-EntraField $exportMembers 'IncludeNested' 'Include nested group members' 'Check' -Tip 'Also list members of nested groups (transitive membership).'

$desktop = [Environment]::GetFolderPath('Desktop')
if (-not $desktop) { $desktop = $HOME }
$primary = Add-EntraPage -Id 'PrimaryPC' -Section 'User-Device Affinity' -Title 'Find Primary PCs' -Description 'Find the primary Windows PC(s) of users you provide (Entra group, CSV or UPN list), either from the devices registered/owned by each user in Entra or from successful Windows sign-in events in the sign-in logs. Exports an Entra import CSV.' -RelativePath 'Get-PrimaryPCFromEntraUsers\Get-PrimaryPCFromEntraUsers.ps1' -Modules @('Microsoft.Graph.Groups','Microsoft.Graph.Users','Microsoft.Graph.Identity.DirectoryManagement') -Scopes @('User.Read.All','GroupMember.Read.All','Device.Read.All')
Add-EntraField $primary 'Source' 'User source' 'Choice' @('Choose a source','Group name','Group ID','User CSV','User UPNs')
Add-EntraField $primary 'GroupName' 'Group name'
Add-EntraField $primary 'GroupId' 'Group ID' -Tip 'Entra group object ID (GUID).'
Add-EntraField $primary 'CsvPath' 'User CSV' 'File' -Tip 'CSV with UserPrincipalName column.'
Add-EntraField $primary 'UserPrincipalName' 'User UPNs' 'Lines' -Tip 'One UPN per line.'
Add-EntraField $primary 'DeviceMode' 'Device selection' 'Choice' @('Latest associated Intune-managed PC','All associated Windows PCs','Most-used PCs (sign-in logs)','All PCs (sign-in logs)') -Tip 'Associated choices use Entra owned/registered devices. Sign-in choices use successful Windows Sign In events; Most returns every eligible PC tied for the highest count. Sign-in devices must resolve in Entra.'
Add-EntraField $primary 'SignInFallback' 'Check sign-ins if no associated PC qualifies' 'Check' -Tip 'Only used when no associated PC qualifies. Returns one eligible Windows PC with the most Windows Sign In events, including failed events. Requires AuditLog.Read.All and Entra ID P1/P2 sign-in logs.'
Add-EntraField $primary 'SignInDays' 'Sign-in lookback days' -Default '30' -Tip 'Requires AuditLog.Read.All, Microsoft.Graph.Reports and applicable Entra ID P1/P2 licensing. Available history depends on tenant retention and access.'
Add-EntraField $primary 'OnlyIntuneDevices' 'Only devices in Intune' 'Check' -Tip 'Confirm device presence in Intune inventory. Requires DeviceManagementManagedDevices.Read.All.'
Add-EntraField $primary 'Verbose' 'Verbose logging' 'Check' -Tip 'Include per-device lookup details in the activity log.'
Add-EntraField $primary 'OutputPath' 'Entra import CSV output' 'Save' -Default (Join-Path $desktop 'PrimaryPCs.csv')

$lastUser = Add-EntraPage -Id 'LastUser' -Section 'User-Device Affinity' -Title 'Device Last User(s)' -Description 'Find who last used (or most often used) Intune managed devices. Pick devices by name, Entra group, CSV or all devices, and get the logged-on user(s) with optional extension attributes in a CSV report.' -RelativePath 'Get-DevicesLastUser.ps1' -Scopes @('DeviceManagementManagedDevices.Read.All','DeviceManagementManagedDevices.ReadWrite.All','DeviceManagementConfiguration.Read.All','DeviceManagementConfiguration.ReadWrite.All','User.Read.All')
Add-EntraField $lastUser 'Source' 'Device source' 'Choice' @('Choose a source','Device names','Entra group','CSV file','All devices')
Add-EntraField $lastUser 'UserMode' 'User selection' 'Choice' @('Latest logged-on user','Most logged-on user(s)','All logged-on users') -Tip 'Latest: newest logon. Most: count userId occurrences in usersLoggedOn and return all tied winners. All: each distinct logged-on user, newest first. One row per device/user; primary-user fallback when no logged-on userId is available.'
Add-EntraField $lastUser 'ExtensionAttributeNumbers' 'User extension attribute columns (optional)' 'CheckList' @(1..15 | ForEach-Object { "extensionAttribute$_" }) -Default 'Choose attributes' -Tip 'Select columns for the next run and CSV exports. Values come from each resolved user; unset attributes are blank.'
Add-EntraField $lastUser 'OutputPath' 'Report CSV output' 'Save' -Default (Join-Path $desktop "intune_device_last_logged_on_user_$(Get-Date -Format 'yyyy-MM-dd').csv")
Add-EntraField $lastUser 'DeviceName' 'Device names' 'Lines' -Tip 'One Intune managed device name per line.'
Add-EntraField $lastUser 'GroupNameOrId' 'Entra group name or ID' -Tip 'Must resolve to exactly one Entra group. Only direct device members are included.'
Add-EntraField $lastUser 'CsvPath' 'Device CSV' 'File' -Tip 'DeviceId, ManagedDeviceId or Id (Intune or Entra device ID); or DeviceName, ManagedDeviceName, Name or displayName. ID takes precedence. Entra group member exports work as-is.'

$attributes = Add-EntraPage -Id 'Attributes' -Section 'Users' -Title 'User Extension Attributes' -Description 'Set or clear a user extension attribute (1-15) for many users at once, from a UPN list or CSV. Cloud-managed users only; synced attributes must be changed in on-premises AD.' -RelativePath 'ExtensionAttributes\Set-ExtensionAttribute.ps1' -Scopes @('User.ReadWrite.All')
Add-EntraField $attributes 'Source' 'User source' 'Choice' @('UPN list','CSV file')
Add-EntraField $attributes 'AttributeNumber' 'Extension attribute' 'Choice' @('1','2','3','4','5','6','7','8','9','10','11','12','13','14','15')
Add-EntraField $attributes 'UserPrincipalName' 'User UPNs' 'Lines' -Tip 'One UPN per line. Synced attributes must be changed in on-premises AD.'
Add-EntraField $attributes 'CsvPath' 'User CSV' 'File' -Tip 'CSV with UserPrincipalName column.'
Add-EntraField $attributes 'Action' 'Attribute action' 'Choice' @('Set','Clear')
Add-EntraField $attributes 'Value' 'Attribute value'
Add-EntraField $attributes 'WhatIf' 'WhatIf preview (no attribute changes)' 'Check'

$authMethods = Add-EntraPage -Id 'AuthMethods' -Section 'Users' -Title 'User Authentication Methods' -Description 'Report each user''s MFA registration status and registered authentication methods, to find users without MFA. Optionally adds registration and 2FA sign-in history from Log Analytics.' -RelativePath 'Get-UserAuthMethodReport.ps1' -Scopes @('User.Read.All','AuditLog.Read.All','UserAuthenticationMethod.Read.All')
Add-EntraField $authMethods 'LogAnalyticsWorkspaceId' 'Log Analytics workspace ID' -Tip 'Optional GUID. Leave blank to skip Log Analytics; supplying an ID also requires Az.Accounts, Az.OperationalInsights, Azure sign-in, and Log Analytics Reader access.'
$authMethods.Fields.LogAnalyticsWorkspaceId.Width = 560
$workspaceNote = [Windows.Controls.TextBlock]::new()
$workspaceNote.Text = 'Optional. Leave blank for a Graph-only report. Enter a workspace ID to include security-info registration audit events and recent sign-ins where a second factor succeeded from Log Analytics.'
$workspaceNote.TextWrapping = 'Wrap'
$workspaceNote.FontSize = 10
$workspaceNote.Margin = [Windows.Thickness]::new(0,4,0,0)
$workspaceNote.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'SubTextBrush')
[void]$authMethods.Fields.LogAnalyticsWorkspaceId.Children.Add($workspaceNote)
Add-EntraField $authMethods 'RegistrationLookbackDays' 'Registration lookback days' -Default '365' -Tip 'AuditLogs history to include (1-730 days). Used only when a workspace ID is supplied.'
Add-EntraField $authMethods 'SignInLookbackDays' '2FA sign-in lookback days' -Default '90' -Tip 'SigninLogs history to include (1-730 days). Used only when a workspace ID is supplied.'

$oathNav = [Windows.Controls.RadioButton]::new()
$oathNav.Content = 'OATH Tokens'; $oathNav.GroupName = 'EntraNavigation'; $oathNav.Style = $script:Window.FindResource('NavItem'); $oathNav.Tag = $script:PagesHost.Items.Count
$oathNav.Add_Checked({ param($sender,$eventArgs) $script:PagesHost.SelectedIndex = [int]$sender.Tag })
[void]$script:NavSections['Users'].Children.Add($oathNav)
$oathTabs = [Windows.Controls.TabControl]::new(); $oathTabs.Style = $script:Window.FindResource('FeatureTabs'); $oathTabs.Tag = 'Ready'
$oathHost = [Windows.Controls.TabItem]::new(); $oathHost.Content = $oathTabs
$script:OathGroup = @{ Title='OATH Tokens'; Navigation=$oathNav; Tabs=$oathTabs; HostTab=$oathHost; SelectedIndex=0 }
$oathHost.Tag = $script:OathGroup
[void]$script:PagesHost.Items.Add($oathHost)

$oath = Add-EntraPage -Id 'Oath' -Section 'Users' -Title 'Upload Hardware OATH Tokens' -Description 'Preview a CSV file, select tokens and upload them unassigned to the connected tenant. Microsoft Graph hardware OATH APIs are in preview.' -RelativePath 'Import-HardwareOathTokens.ps1' -Scopes @('Policy.ReadWrite.AuthenticationMethod') -Group $script:OathGroup -TabLabel 'Upload'
$oath.OathPreviewReady = $false
$oath.OathArguments = $null
$oath.Run.Content = 'Upload selected'
Add-EntraField $oath 'TokenFile' 'Token CSV' 'File' -Tip 'UTF-8 CSV with serial number and secret key columns.'
Add-EntraField $oath 'Manufacturer' 'Manufacturer (if missing from file)'
Add-EntraField $oath 'Model' 'Model (if missing from file)'
Add-EntraField $oath 'Interval' 'Interval seconds (if missing)' 'Choice' @('Choose interval','30','60')
Add-EntraField $oath 'HashFunction' 'Hash (if missing)' 'Choice' @('Choose hash','hmacsha1','hmacsha256')
$oath.PreviewTokens = New-EntraButton -Text 'Preview tokens' -Tip 'Validate the file locally without connecting to Graph'
$oath.PreviewTokens.Tag = $oath
[void]$oath.Actions.Children.Insert(0,$oath.PreviewTokens)
$oath.PreviewTokens.Add_Click({
    param($sender,$eventArgs)
    $page = $sender.Tag
    try {
        $arguments = Get-EntraOathPreviewArguments $page
        Clear-EntraOathPreview $page
        $page.OathArguments = $arguments
        $page.Table.Columns[0].Visibility = 'Visible'
        Start-EntraOperation -Page $page -Kind 'OathPreview' -PreparedInvocation @{ Parameters=$arguments; Summary=''; Preview=$true }
    } catch { Write-EntraActivity $page $_.Exception.Message 'ERROR' }
})
$oath.Table.AutoGenerateColumns = $false
$oath.Table.IsReadOnly = $false
$includeColumn = [Windows.Controls.DataGridCheckBoxColumn]::new()
$oath.OathSelectAll = [Windows.Controls.CheckBox]::new()
$oath.OathSelectAll.Content = 'Include'
$oath.OathSelectAll.ToolTip = 'Select or deselect all visible preview rows'
$oath.OathSelectAll.Tag = $oath
$oath.OathSelectAll.IsEnabled = $false
$oath.OathSelectAll.Add_Click({
    param($sender,$eventArgs)
    $page = $sender.Tag
    [void]$page.Table.CommitEdit([Windows.Controls.DataGridEditingUnit]::Cell, $true)
    [void]$page.Table.CommitEdit([Windows.Controls.DataGridEditingUnit]::Row, $true)
    $visible = @($page.Table.ItemsSource | Where-Object { $_.PSObject.Properties['Include'] })
    $include = $page.OathSelectionMixed -or [bool]$sender.IsChecked
    foreach ($row in $visible) { $row.Include = $include }
    Update-EntraResults $page
})
$includeColumn.Header = $oath.OathSelectAll
$includeColumn.Binding = [Windows.Data.Binding]::new('Include')
$includeColumn.Binding.Mode = 'TwoWay'
$editingStyle = [Windows.Style]::new([Windows.Controls.CheckBox], $includeColumn.EditingElementStyle)
[void]$editingStyle.Setters.Add([Windows.Setter]::new([Windows.FrameworkElement]::TagProperty, $oath))
$rowClick = [Windows.RoutedEventHandler]{
    param($sender,$eventArgs)
    $binding = $sender.GetBindingExpression([Windows.Controls.Primitives.ToggleButton]::IsCheckedProperty)
    if ($binding) { $binding.UpdateSource() }
    Update-EntraOathSelection $sender.Tag
}
[void]$editingStyle.Setters.Add([Windows.EventSetter]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $rowClick))
$includeColumn.EditingElementStyle = $editingStyle
[void]$oath.Table.Columns.Add($includeColumn)
$oath.Table.Tag = $oath
$oath.Table.Add_CellEditEnding({
    param($sender,$eventArgs)
    $update = [Action[object]]{ param($page) Update-EntraOathSelection $page }
    [void]$sender.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, $update, $sender.Tag)
})
foreach ($name in @('Row','SerialNumber','Manufacturer','Model','Interval','Hash','Status','Detail')) {
    $column = [Windows.Controls.DataGridTextColumn]::new()
    $column.Header = $name
    $column.Binding = [Windows.Data.Binding]::new($name)
    $column.IsReadOnly = $true
    [void]$oath.Table.Columns.Add($column)
}

$oathInventory = Add-EntraPage -Id 'OathInventory' -Section 'Users' -Title 'Manage Hardware OATH Tokens' -Description 'Load Graph beta hardware token inventory, then assign or delete an available, unassigned token. Legacy tokens may not appear. Assigned tokens require user activation.' -RelativePath 'Manage-HardwareOathTokens.ps1' -Scopes @('Policy.Read.All') -Group $script:OathGroup -TabLabel 'Manage'
$oathInventory.InventoryTenant = ''
$oathInventory.Run.Content = 'Load tokens'
Add-EntraField $oathInventory 'TargetUser' 'User principal name' -Tip 'UPN of the user who will activate the selected token.'
$oathInventory.AssignToken = New-EntraButton -Text 'Assign selected' -Tip 'Assign the selected available token without activating it'
$oathInventory.AssignToken.Tag = $oathInventory
$oathInventory.AssignToken.IsEnabled = $false
[void]$oathInventory.Actions.Children.Insert(1,$oathInventory.AssignToken)
$oathInventory.AssignToken.Add_Click({
    param($sender,$eventArgs)
    try { Start-EntraOperation -Page $sender.Tag -PreparedInvocation (Get-EntraOathInventoryAssignment $sender.Tag) }
    catch { Write-EntraActivity $sender.Tag $_.Exception.Message 'ERROR' }
})
$oathInventory.DeleteToken = New-EntraButton -Text 'Delete selected' -Tip 'Permanently delete the selected available, unassigned token'
$oathInventory.DeleteToken.Tag = $oathInventory
$oathInventory.DeleteToken.IsEnabled = $false
[void]$oathInventory.Actions.Children.Insert(2,$oathInventory.DeleteToken)
$oathInventory.DeleteToken.Add_Click({
    param($sender,$eventArgs)
    try { Start-EntraOperation -Page $sender.Tag -PreparedInvocation (Get-EntraOathInventoryDeletion $sender.Tag) }
    catch { Write-EntraActivity $sender.Tag $_.Exception.Message 'ERROR' }
})
$oathInventory.Table.SelectionMode = 'Single'
$oathInventory.Table.SelectionUnit = 'FullRow'
$oathInventory.Table.Tag = $oathInventory
$oathInventory.Table.Add_SelectionChanged({ param($sender,$eventArgs) Update-EntraOathInventorySelection $sender.Tag })
$oathInventory.Controls.TargetUser.Tag = $oathInventory
$oathInventory.Controls.TargetUser.Add_TextChanged({ param($sender,$eventArgs) Update-EntraOathInventorySelection $sender.Tag })

$cleanup = Add-EntraPage -Id 'DeviceCleanup' -Section 'Devices' -Title 'Device Cleanup' -Description 'Find stale or unwanted Entra devices (inactive Windows devices, a CSV, or device names), review their Intune/Autopilot status, and delete the ones you select. Preview mode makes no changes.' -RelativePath 'Invoke-EntraDeviceCleanup.ps1' -Scopes @('Device.Read.All')
$cleanup.Run.Content = 'Load devices'
Add-EntraField $cleanup 'Source' 'Device source' 'Choice' @('Entra lookup','CSV file','Device names') -Tip 'Entra lookup: inactive Windows devices. CSV file: devices listed in a CSV. Device names: exact names typed below.'
Add-EntraField $cleanup 'CsvPath' 'Device CSV' 'File' -Tip 'Entra group/device export or CSV with DeviceName/displayName, deviceId, id/ObjectId or serialNumber/Serial Number.'
Add-EntraField $cleanup 'InactivityDays' 'Inactive for at least (days)' -Default '90' -Tip 'Fast mode uses approximate Entra sign-in only; full verification also includes Intune sync. Devices with no activity are included.'
Add-EntraField $cleanup 'DeviceNames' 'Device names' 'Lines' -Tip 'One exact device name per line. Every Entra device with a matching name is listed.'
Add-EntraField $cleanup 'FullVerification' 'Verify Intune and Autopilot' 'Check' -Tip 'Off: MDM and Autopilot are unverified Entra indicators, and activity excludes Intune sync. On: inspect linked inventories.'
$cleanupNote = [Windows.Controls.TextBlock]::new()
$cleanupNote.Text = '* Fast mode: MDM and Autopilot are unverified Entra indicators; activity excludes Intune sync.'
$cleanupNote.TextWrapping = 'Wrap'
$cleanupNote.MaxWidth = 350
$cleanupNote.SetResourceReference([Windows.Controls.TextBlock]::ForegroundProperty, 'SubTextBrush')
[void]$cleanup.Fields.FullVerification.Children.Add($cleanupNote)
Add-EntraField $cleanup 'NameFilter' 'Device name contains'
Add-EntraField $cleanup 'JoinFilter' 'Join type' 'Choice' @('All','Microsoft Entra joined','Microsoft Entra registered','Microsoft Entra hybrid joined','Unknown')
Add-EntraField $cleanup 'ManagedFilter' 'MDM / Intune managed' 'Choice' @('All','Yes','No') -Tip 'Fast mode shows the Entra MDM indicator, not verified Intune management.'
Add-EntraField $cleanup 'Preview' 'Preview only (no changes)' 'Check'
Add-EntraField $cleanup 'Acknowledge' 'I acknowledge explicit deletion of remaining cloud Entra objects' 'Check'
$cleanup.Controls.Preview.IsChecked = $true
$cleanup.Table.AutoGenerateColumns = $false
$cleanup.Table.SelectionMode = 'Extended'
$cleanup.Table.SelectionUnit = 'FullRow'
foreach ($name in @('Device Name','Join Type','Enabled','Intune managed','Autopilot','Activity date','Device ID','Status')) {
    $column = [Windows.Controls.DataGridTextColumn]::new(); $column.Header = $name
    if ($name -eq 'Intune managed') { $column.Header = 'MDM / Intune*' }
    if ($name -eq 'Autopilot') { $column.Header = 'Autopilot*' }
    $binding = [Windows.Data.Binding]::new($name)
    if ($name -eq 'Activity date') { $binding.StringFormat = 'yyyy-MM-dd HH:mm:ss'; $column.Header = 'Activity date (UTC)' }
    $column.Binding = $binding; $column.SortMemberPath = $name; $column.MinWidth = $(if ($name -in @('Enabled','Autopilot')) { 80 } else { 110 }); $column.MaxWidth = 420
    $column.Width = [Windows.Controls.DataGridLength]::new($(switch ($name) { 'Device Name' { 180 } 'Serial Number' { 150 } 'Join Type' { 210 } 'Enabled' { 85 } 'Autopilot' { 90 } 'Activity date' { 180 } 'Device ID' { 270 } 'Status' { 260 } default { 125 } }))
    $textStyle = [Windows.Style]::new([Windows.Controls.TextBlock])
    [void]$textStyle.Setters.Add([Windows.Setter]::new([Windows.FrameworkElement]::MarginProperty,[Windows.Thickness]::new(7,5,7,5)))
    [void]$textStyle.Setters.Add([Windows.Setter]::new([Windows.Controls.TextBlock]::TextTrimmingProperty,[Windows.TextTrimming]::CharacterEllipsis))
    [void]$textStyle.Setters.Add([Windows.Setter]::new([Windows.FrameworkElement]::ToolTipProperty,[Windows.Data.Binding]::new($name)))
    $column.ElementStyle = $textStyle
    [void]$cleanup.Table.Columns.Add($column)
}
$bitLocker = Add-EntraPage -Id 'BitLocker' -Section 'Devices' -Title 'BitLocker Key Presence' -Description 'Check whether Intune-managed Windows devices have a BitLocker recovery key stored in Entra, with the newest key date and last Entra sign-in. Pick devices by name, Entra group, CSV or all devices.' -RelativePath 'Get-IntuneBitLockerKeyPresence.ps1' -Scopes @('BitlockerKey.ReadBasic.All','DeviceManagementManagedDevices.Read.All','Device.Read.All')
$bitLocker.Table.Tag = 'BitLocker'
Add-EntraField $bitLocker 'Source' 'Device source' 'Choice' @('Choose a source','All devices','Device names','CSV file','Entra group')
Add-EntraField $bitLocker 'DeviceName' 'Device names' 'Lines' -Tip 'One exact Intune-managed Windows device name per line.'
Add-EntraField $bitLocker 'CsvPath' 'Device CSV' 'File' -Tip 'CSV with DeviceId, ManagedDeviceId or Id; or DeviceName, ManagedDeviceName, Name or displayName. Device IDs take precedence.'
Add-EntraField $bitLocker 'GroupNameOrId' 'Entra group name or ID' -Tip 'Only direct device members that are Intune-managed Windows devices are checked.'

$cleanup.DeleteSelected = New-EntraButton -Text 'Delete selected' -Tip 'Delete selected eligible cloud devices' -Glyph ([string][char]0xE74D)
$cleanup.DeleteSelected.IsEnabled = $false; $cleanup.DeleteSelected.Tag = $cleanup
[void]$cleanup.Actions.Children.Insert(1,$cleanup.DeleteSelected)
$cleanup.DisableSelected = New-EntraButton -Text 'Disable selected' -Tip 'Disable selected enabled cloud devices in Entra' -Glyph ([string][char]0xE733)
$cleanup.DisableSelected.IsEnabled = $false; $cleanup.DisableSelected.Tag = $cleanup
[void]$cleanup.Actions.Children.Insert(1,$cleanup.DisableSelected)
$cleanup.SelectAll = New-EntraButton -Tip 'Select all visible eligible devices' -Glyph ([string][char]0xE8B3)
$cleanup.ClearSelection = New-EntraButton -Tip 'Clear selection' -Glyph ([string][char]0xE8E6)
foreach ($key in @('SelectAll','ClearSelection')) {
    $cleanup[$key].Tag = $cleanup
    $cleanup[$key].IsEnabled = $false
}
[void]$cleanup.Actions.Children.Insert(1,$cleanup.SelectAll)
[void]$cleanup.Actions.Children.Insert(2,$cleanup.ClearSelection)
$cleanup.SelectAll.Add_Click({
    param($sender,$eventArgs)
    if ($script:Job) { return }
    $page = $sender.Tag
    $eligible = @(Get-EntraCleanupEligibleRows $page)
    $page.BulkSelecting = $true
    try {
        $page.Table.SelectedItems.Clear()
        foreach ($row in $eligible) { [void]$page.Table.SelectedItems.Add($row) }
    } finally { $page.BulkSelecting = $false }
    Update-EntraCleanupSelection $page
})
$cleanup.ClearSelection.Add_Click({
    param($sender,$eventArgs)
    if ($script:Job) { return }
    $sender.Tag.Table.SelectedItems.Clear()
    Update-EntraCleanupSelection $sender.Tag
})
$cleanup.DeleteSelected.Add_Click({
    param($sender,$eventArgs)
    try { Start-EntraOperation -Page $sender.Tag -PreparedInvocation (Get-EntraCleanupDeletionInvocation $sender.Tag) }
    catch { Write-EntraActivity $sender.Tag $_.Exception.Message 'ERROR' }
})
$cleanup.DisableSelected.Add_Click({
    param($sender,$eventArgs)
    try { Start-EntraOperation -Page $sender.Tag -PreparedInvocation (Get-EntraCleanupDisableInvocation $sender.Tag) }
    catch { Write-EntraActivity $sender.Tag $_.Exception.Message 'ERROR' }
})
$cleanup.Table.Tag = $cleanup
$cleanup.Table.Add_SelectionChanged({ param($sender,$eventArgs) if (-not $sender.Tag.BulkSelecting) { Update-EntraCleanupSelection $sender.Tag } })
foreach ($key in @('NameFilter','JoinFilter','ManagedFilter')) {
    $control = $cleanup.Controls[$key]; $control.Tag = $cleanup
    if ($control -is [Windows.Controls.ComboBox]) {
        $control.Add_SelectionChanged({ param($sender,$eventArgs) Update-EntraResults $sender.Tag })
    } else { $control.Add_TextChanged({ param($sender,$eventArgs) Update-EntraResults $sender.Tag }) }
}

foreach ($page in $script:Pages) {
    if ($page.Id -eq 'PrimaryPC') {
        foreach ($key in @('GroupName','GroupId','CsvPath','UserPrincipalName')) {
            $page.Controls[$key].Tag = $page
            $page.Controls[$key].Add_TextChanged({ param($sender,$eventArgs) Update-EntraRunAvailability $sender.Tag })
        }
        $page.Controls.DeviceMode.Tag = $page
        $page.Controls.DeviceMode.Add_SelectionChanged({ param($sender,$eventArgs) Update-EntraForm $sender.Tag })
    } elseif ($page.Id -eq 'Oath') {
        $page.Controls.TokenFile.Tag = $page
        $page.Controls.TokenFile.Add_TextChanged({
            param($sender,$eventArgs)
            Clear-EntraOathPreview $sender.Tag
        })
        foreach ($key in @('Manufacturer','Model')) {
            $page.Controls[$key].Tag = $page
            $page.Controls[$key].Add_TextChanged({ param($sender,$eventArgs) Clear-EntraOathPreview $sender.Tag })
        }
        foreach ($key in @('Interval','HashFunction')) {
            $page.Controls[$key].Tag = $page
            $page.Controls[$key].Add_SelectionChanged({ param($sender,$eventArgs) Clear-EntraOathPreview $sender.Tag })
        }
    } elseif ($page.Id -eq 'AuthMethods') {
        $page.Controls.LogAnalyticsWorkspaceId.Tag = $page
        $page.Controls.LogAnalyticsWorkspaceId.Add_TextChanged({
            param($sender,$eventArgs)
            Update-EntraForm $sender.Tag
        })
    } elseif ($page.Id -eq 'ExportMembers') {
        $page.Controls.GroupNameOrId.Tag = $page
        $page.Controls.GroupNameOrId.Add_TextChanged({ param($sender,$eventArgs) Update-EntraRunAvailability $sender.Tag })
    } elseif ($page.Id -eq 'BitLocker') {
        foreach ($key in @('DeviceName','CsvPath','GroupNameOrId')) {
            $page.Controls[$key].Tag = $page
            $page.Controls[$key].Add_TextChanged({ param($sender,$eventArgs) Update-EntraRunAvailability $sender.Tag })
        }
    }
    foreach ($key in @('Source','Action','SignInFallback')) {
        if ($page.Controls.ContainsKey($key)) {
            $control = $page.Controls[$key]
            $control.Tag = $page
            $handler = { param($sender,$eventArgs) Update-EntraForm $sender.Tag }
            if ($control -is [Windows.Controls.CheckBox]) { $control.Add_Checked($handler); $control.Add_Unchecked($handler) }
            else { $control.Add_SelectionChanged($handler) }
        }
    }
    $page.Available = Test-Path -LiteralPath $page.Path -PathType Leaf
    Update-EntraRunAvailability $page
    if (-not $page.Available) { Write-EntraActivity $page "Missing script: $($page.Path)" 'ERROR' }
    Update-EntraForm $page; Update-EntraResults $page
}
function Get-EntraCurrentPage {
    $hostTab = $script:PagesHost.SelectedItem
    if (-not $hostTab) { return $null }
    $item = $hostTab.Tag
    if ($item -and $item.ContainsKey('Tabs')) {
        if (-not $item.Tabs.SelectedItem) { return $null }
        return $item.Tabs.SelectedItem.Tag
    }
    return $item
}
function Update-EntraCurrentPage {
    $page = Get-EntraCurrentPage
    if (-not $page) { return }
    $script:Window.FindName('PageTitle').Text = if ($page.Id -in @('Oath','OathInventory')) { $script:OathGroup.Title } else { $page.Title }
    $script:Window.FindName('PageDescription').Text = $page.Description
    $page.Navigation.IsChecked = $true
}
$script:OathGroup.Tabs.SelectedIndex = 0
$script:OathGroup.Tabs.Add_SelectionChanged({
    param($sender,$eventArgs)
    if ($eventArgs.OriginalSource -ne $sender) { return }
    if ($sender.Tag -eq 'Busy') {
        if ($sender.SelectedIndex -ne $script:OathGroup.SelectedIndex) { $sender.SelectedIndex = $script:OathGroup.SelectedIndex }
        return
    }
    if ($sender.SelectedIndex -ge 0) { $script:OathGroup.SelectedIndex = $sender.SelectedIndex }
    if ($script:PagesHost.SelectedItem -eq $script:OathGroup.HostTab) { Update-EntraCurrentPage }
})
$script:PagesHost.Add_SelectionChanged({
    param($sender,$eventArgs)
    if ($eventArgs.OriginalSource -eq $sender) { Update-EntraCurrentPage }
})
$startNavigation = @($script:NavSections.Values | ForEach-Object { $_.Children } | Select-Object -First 1)[0]
$script:PagesHost.SelectedIndex = -1
$script:PagesHost.SelectedIndex = [int]$startNavigation.Tag
$startNavigation.IsChecked = $true
$script:Window.FindName('ConnectButton').Add_Click({ Start-EntraOperation -Page (Get-EntraCurrentPage) -Kind 'Connect' })
$script:Window.FindName('DisconnectButton').Add_Click({ Start-EntraOperation -Page (Get-EntraCurrentPage) -Kind 'Disconnect' })
$script:Window.FindName('ThemeButton').Add_Click({
    param($sender,$eventArgs)
    $colors = if ($script:IsDark) {
        @{ BgBrush='#f5f6f8'; SurfaceBrush='#ffffff'; InputBgBrush='#ffffff'; TextBrush='#20252d'; SubTextBrush='#596575'; BorderBrush2='#d5dae1'; SelectionBrush='#fce7ea'; SuccessBrush='#147d55'; WarningBrush='#926200'; ErrorBrush='#b42332'; SecondaryBrush='#eef1f5'; SecondaryBtnHover='#e8ecf1'; DisabledBackground='#eceff3'; DisabledBorder='#d5dae1'; DisabledForeground='#8a94a3' }
    } else {
        @{ BgBrush='#191c22'; SurfaceBrush='#252b34'; InputBgBrush='#20252d'; TextBrush='#e6e9ef'; SubTextBrush='#9ca8b7'; BorderBrush2='#39424e'; SelectionBrush='#49272e'; SuccessBrush='#36c18f'; WarningBrush='#fbbf24'; ErrorBrush='#ff8791'; SecondaryBrush='#2c3541'; SecondaryBtnHover='#303946'; DisabledBackground='#30343b'; DisabledBorder='#454b54'; DisabledForeground='#8b93a1' }
    }
    foreach ($key in $colors.Keys) { $script:Window.Resources[$key] = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($colors[$key])) }
    $script:IsDark = -not $script:IsDark
    $sender.Content = if ($script:IsDark) { 'Light theme' } else { 'Dark theme' }
    $sender.ToolTip = "Switch to the $($sender.Content.ToString().ToLowerInvariant())"
})
$script:Timer = [Windows.Threading.DispatcherTimer]::new()
$script:Timer.Interval = [TimeSpan]::FromMilliseconds(200)
$script:Timer.Add_Tick({ Receive-EntraOperation })
$script:Window.Add_Closing({
    param($sender,$eventArgs)
    if ($script:Job) {
        $eventArgs.Cancel = $true
        if ([Windows.MessageBox]::Show($script:Window,'Stop the active operation and close? Completed changes cannot be undone.','Operation running','YesNo','Warning') -eq 'Yes') {
            $script:CloseRequested = $true
            Stop-EntraOperation
        }
    }
})
$script:Window.Add_Closed({
    $script:Timer.Stop()
    if ($script:Runspace) {
        $script:Runspace.Dispose()
        $script:Runspace = $null
    }
})
if ($ValidateOnly) {
    $script:Window.Measure([Windows.Size]::new(1280,900))
    $script:Window.Arrange([Windows.Rect]::new(0,0,1280,900))
    $script:Window.UpdateLayout()
    [pscustomobject]@{ Title=$script:Window.Title; PageCount=$script:Pages.Count; MissingScripts=@($script:Pages | Where-Object { -not $_.Available }).Count; Window=$script:Window; Pages=$script:Pages }
} else {
    try {
        Disconnect-ToolboxStartupGraph
    } catch {
        [void][System.Windows.MessageBox]::Show("Unable to disconnect the existing Microsoft Graph context at startup: $($_.Exception.Message)`n`nThe existing context may still be reused.", 'Microsoft Graph', 'OK', 'Warning')
    }
    Initialize-EntraConnection
    [void]$script:Window.ShowDialog()
}