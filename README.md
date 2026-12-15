# Entra Toolbox

The GUI is backed by standalone, parameter-driven feature scripts. Keep the whole `EntraToolbox` folder together when moving or copying it. Internal feature and worker paths resolve relative to the launcher, not the current working directory.

The toolbox window has its own icon and can be pinned from its taskbar button. A pinned item uses the current PowerShell executable (or the matching edition when hosted elsewhere), `-NoProfile`, and default toolbox settings; tenant and other command-line arguments are not retained. Script execution must be allowed by the applicable PowerShell execution policy. If the toolbox folder is moved, unpin and pin it again. Keep `EntraToolbox.ico` and `Shared\Set-ToolboxTaskbar.ps1` with the launcher. The separate PowerShell console retains its own icon.

The taskbar uses a content-versioned copy of the bundled icon in `%LOCALAPPDATA%\BlomqvistDK.EntraToolbox\Icons` and an icon-versioned taskbar group identity so Windows does not reuse an older group image after an update. The identity stays the same while the icon is unchanged. Close and reopen the toolbox after updating it. After an icon change, unpin any existing pinned item and pin the reopened toolbox again; the old pin belongs to the previous taskbar identity.

```text
EntraToolbox/
|-- Invoke-EntraToolbox-GUI.ps1
|-- EntraToolbox.ico
|-- Features/
|   |-- Add-MembersToAADGroup/Add-MembersToEntraGroup.ps1
|   |-- Create-AADGroups/Create-EntraSecurityGroupsFromCsv.ps1
|   |-- Get-PrimaryPCFromEntraUsers/Get-PrimaryPCFromEntraUsers.ps1
|   |-- Get-DevicesLastUser.ps1
|   |-- Get-IntuneBitLockerKeyPresence.ps1
|   |-- Import-HardwareOathTokens.ps1
|   |-- Manage-HardwareOathTokens.ps1
|   |-- ExtensionAttributes/Set-ExtensionAttribute.ps1
|   `-- Invoke-EntraDeviceCleanup.ps1
|-- Shared/Invoke-EntraToolboxOperation.ps1
|-- Shared/Set-ToolboxTaskbar.ps1
|-- Tests/Test-EntraToolbox.ps1
`-- README.md
```

No bundled runtime templates are required, so there is no `Resources` directory. Existing sample files, reports, unrelated tools, and dated backups remain outside this folder. The old launcher and active feature scripts were moved completely; update existing shortcuts and automation paths.

## PowerShell Modules

Install the Graph modules used by the toolbox features. Modules are loaded as needed; the GUI does not install them automatically.

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
Install-Module Microsoft.Graph.Groups -Scope CurrentUser
Install-Module Microsoft.Graph.Users -Scope CurrentUser
Install-Module Microsoft.Graph.Identity.DirectoryManagement -Scope CurrentUser
```

For **User Authentication Methods**, install these optional modules only when using a Log Analytics workspace:

```powershell
Install-Module Az.Accounts -Scope CurrentUser
Install-Module Az.OperationalInsights -Scope CurrentUser
```

`Microsoft.Graph.Reports` is additionally required when using Find Primary PCs with `-DeviceSource SignInLogs` or `-SignInFallback`:

```powershell
Install-Module Microsoft.Graph.Reports -Scope CurrentUser
```

The signed-in account still needs the required delegated Graph permissions and consent, Intune roles, and licensing for the selected operation. `Shared/Invoke-EntraToolboxOperation.ps1` is included in this folder and does not need to be installed separately.

## Launch

Run these examples from the toolbox root, or supply an absolute launcher path:

```powershell
powershell.exe -NoProfile -STA -File .\Invoke-EntraToolbox-GUI.ps1
pwsh.exe -NoProfile -STA -File .\Invoke-EntraToolbox-GUI.ps1 -TenantId 'tenant-guid'
```

Requires Windows and Windows PowerShell 5.1 or newer in STA mode. Install Microsoft.Graph.Authentication and the task-specific Microsoft.Graph.Groups, Microsoft.Graph.Users, Microsoft.Graph.Identity.DirectoryManagement, and Microsoft.Graph.Reports modules as needed. The GUI checks required modules without installing them automatically. Delegated sign-in, appropriate Graph consent, administrator roles, and licensing for the selected operation are still required.

On startup, the GUI loads `Microsoft.Graph.Authentication` and reads the local `Get-MgContext` once. An existing context immediately populates the connection indicator, account, tenant, and Sign out button; no context leaves the GUI disconnected. This check does not prompt for sign-in, request permissions, or make a Graph request. The indicator reflects context presence, not token validity or sufficient feature permissions; operations still check the required scopes and tenant. Connection-check failures are shown in the sidebar and activity log.

To reuse a live connection, launch the GUI from the same STA PowerShell process where you connected:

```powershell
Connect-MgGraph -Scopes 'User.Read.All'
.\Invoke-EntraToolbox-GUI.ps1
```

Starting `powershell.exe` or `pwsh.exe` creates a separate process and does not inherit another process's live Graph context. If an existing context belongs to a different tenant than `-TenantId`, the GUI shows the actual connection and a warning; operations remain blocked until you sign out and reconnect to the requested tenant.

`-ScriptsRoot` optionally selects an alternative feature directory with the same nested layout as `Features`. It does not change where the GUI loads its bundled `Shared` worker:

```powershell
pwsh.exe -NoProfile -STA -File .\Invoke-EntraToolbox-GUI.ps1 -ScriptsRoot 'D:\EntraFeatures'
```

## Feature Inventory

The GUI's left menu groups features under section headings in this order, and opens on the first item (Find Primary PCs).

| Menu section | Feature | Standalone script | Behavior |
| --- | --- | --- | --- |
| User-Device Affinity | Find Primary PCs | [Get-PrimaryPCFromEntraUsers.ps1](Features/Get-PrimaryPCFromEntraUsers/Get-PrimaryPCFromEntraUsers.ps1) | Read-only Entra Latest/All or sign-in-only Most/All Windows-PC discovery and CSV export |
| User-Device Affinity | Device Last User(s) | [Get-DevicesLastUser.ps1](Features/Get-DevicesLastUser.ps1) | Read-only Intune Latest/Most/All logged-on user report and CSV export |
| Groups | Add Group Members | [Add-MembersToEntraGroup.ps1](Features/Add-MembersToAADGroup/Add-MembersToEntraGroup.ps1) | Adds users, devices, or groups; supports WhatIf |
| Groups | Create Security Groups | [Create-EntraSecurityGroupsFromCsv.ps1](Features/Create-AADGroups/Create-EntraSecurityGroupsFromCsv.ps1) | Creates/reuses groups and adds optional nested memberships |
| Users | User Extension Attributes | [Set-ExtensionAttribute.ps1](Features/ExtensionAttributes/Set-ExtensionAttribute.ps1) | Sets/clears extension attributes; supports WhatIf |
| Users | User Authentication Methods | [Get-UserAuthMethodReport.ps1](Features/Get-UserAuthMethodReport.ps1) | Read-only MFA registration and method report; optional Log Analytics registration events and second-factor sign-in history |
| Users | OATH Tokens | [Import-HardwareOathTokens.ps1](Features/Import-HardwareOathTokens.ps1), [Manage-HardwareOathTokens.ps1](Features/Manage-HardwareOathTokens.ps1) | Upload, list, assign, and delete hardware tokens using Microsoft Graph beta |
| Devices | Device Cleanup | [Invoke-EntraDeviceCleanup.ps1](Features/Invoke-EntraDeviceCleanup.ps1) | Inspects devices from a CSV, an Entra stale-device lookup or typed names, then disables or deletes selected cloud-device records |
| Devices | BitLocker Key Presence | [Get-IntuneBitLockerKeyPresence.ps1](Features/Get-IntuneBitLockerKeyPresence.ps1) | Read-only presence and newest key creation-date lookup for Intune-managed Windows devices |

`Shared/Invoke-EntraToolboxOperation.ps1` is the GUI's internal background runner for authentication, tenant verification, module loading, and result queuing. Feature scripts do not need to load the GUI or this runner to execute independently.

## Standalone Examples

Supply the required inputs to avoid interactive file selection. Feature scripts support `-PassThru` for structured results and `-SkipGraphConnect` to require an existing session with the necessary scopes. These switches do not grant permissions or make a write operation read-only. Where supported, `-NonInteractive` disables optional console prompts. Authentication may still be interactive without `-SkipGraphConnect`.

Use `Get-Help` on a feature script for its complete parameters and CSV schema. Input paths and explicit output destinations remain caller-supplied; omitted output paths retain their existing defaults, including working-directory-based CSV exports.

### Upload Hardware OATH Tokens

Choose **OATH Tokens** in the Users menu and open the **Upload** tab. The **Manage** tab contains inventory, assignment, and deletion. Upload opens initially; the last selected tab is remembered when navigating away and back. Each tab keeps its own inputs, results, and activity. Tab switching is disabled while an operation is running.

Select a UTF-8 CSV file. The first row must contain `SerialNumber` and `SecretKey` headers; `Manufacturer`, `Model`, `Interval` (or `TimeIntervalInSeconds`), and `HashFunction` are optional. Comma or semicolon delimiters are detected from the header. Preserve leading zeroes in serial numbers when preparing the CSV.

Enter manufacturer and model and select interval (30 or 60 seconds) and hash (`hmacsha1` or `hmacsha256`) for values missing from the file. Nonblank file values take precedence. Choose the settings that match the physical tokens; incorrect settings can prevent authentication. Click **Preview tokens**, correct any invalid or duplicate rows, and preview again. Select tokens using the checkboxes; the **Include** header checkbox selects or deselects only the rows currently visible in the filtered preview, leaving hidden selections unchanged. Sign in, and click **Upload selected**. The confirmed tenant and selected count are shown before changes. A changed file or settings require a fresh preview.

The feature creates unassigned tokens; it does not assign or activate them. It sends one request per token, continues after individual failures, and reports uncertain outcomes separately. No automatic request retry is used; check the tenant inventory before retrying an uncertain outcome. Stopping an upload can leave partial changes. The input file contains secrets: protect it appropriately. Secrets are sent to Microsoft Graph but are not included in preview, result exports or activity logs.

This feature requires delegated `Policy.ReadWrite.AuthenticationMethod`, consent, and an appropriate Entra role such as Authentication Policy Administrator. The hardware OATH API uses Microsoft Graph **beta**, which Microsoft states is subject to change and not supported for production applications. See [Microsoft's OATH guidance](https://learn.microsoft.com/en-us/entra/identity/authentication/how-to-mfa-manage-oath-tokens) and [Graph create-token API](https://learn.microsoft.com/en-us/graph/api/authenticationmethoddevice-post-hardwareoathdevices?view=graph-rest-beta).

### Manage Hardware OATH Tokens

Click **Load tokens** to list available, assigned, and activated hardware tokens returned by the Graph inventory API. Legacy tokens may not appear in Graph inventory lookups; see Microsoft's [legacy-token troubleshooting](https://learn.microsoft.com/en-us/entra/identity/authentication/how-to-mfa-manage-oath-tokens#user-has-two-tokens-with-the-same-serial-number). Select one available, unassigned token, enter the user's principal name, and click **Assign selected**. Confirm the token, user, and tenant before assigning. Reload the inventory before each subsequent assignment; if the outcome is uncertain, check the inventory before retrying.

To permanently remove a token from the tenant, select an available, unassigned token and click **Delete selected**. Confirm its serial number and tenant. Microsoft Graph requires assigned tokens to be unassigned first; this feature does not unassign them. Reload the inventory before another token change, and check the inventory before retrying an uncertain deletion.

Assignment does not activate the token. The user must sign in to [Security info](https://mysignins.microsoft.com/security-info), choose **Add sign-in method** > **Hardware token**, and provide the serial number and current code from the physical token. The hardware OATH authentication policy must permit the user.

Listing requires delegated `Policy.Read.All` and a supported role such as Global Reader or Authentication Policy Administrator. Assignment also requires delegated `UserAuthenticationMethod.ReadWrite.All` and an appropriate role such as Authentication Administrator or Privileged Authentication Administrator; role restrictions for privileged users apply. Both operations use Microsoft Graph **beta**, and the documented APIs are available only in the global service. See the [list](https://learn.microsoft.com/en-us/graph/api/authenticationmethoddevice-list-hardwareoathdevices?view=graph-rest-beta) and [assignment](https://learn.microsoft.com/en-us/graph/api/authentication-post-hardwareoathmethods?view=graph-rest-beta) documentation.

Deletion also requires delegated `Policy.ReadWrite.AuthenticationMethod` and an appropriate role such as Authentication Policy Administrator. See the [delete-token API](https://learn.microsoft.com/en-us/graph/api/authenticationmethoddevice-delete-hardwareoathdevices?view=graph-rest-beta).

Hardware OATH requests require a healthy global Graph session. If the toolbox reports that the session needs reconnecting, sign out and sign in again.

### BitLocker Key Presence

```powershell
.\Features\Get-IntuneBitLockerKeyPresence.ps1 -DeviceName 'PC-001'
.\Features\Get-IntuneBitLockerKeyPresence.ps1 -CsvPath 'C:\Inputs\devices.csv' -PassThru
.\Features\Get-IntuneBitLockerKeyPresence.ps1 -GroupNameOrId 'Windows Devices'
.\Features\Get-IntuneBitLockerKeyPresence.ps1 -AllDevices -SkipGraphConnect -PassThru
```

The GUI's **Device source** supports tenant-wide **All devices**, exact **Device names**, **CSV file**, or direct device members of an **Entra group**. The population is Intune-managed Windows devices. Only **All devices** retrieves the tenant-wide Windows device and recovery-key metadata collections; the other sources query individual device identifiers and their key metadata. CSV input accepts `DeviceId`, `ManagedDeviceId` or `Id` (Intune managed-device ID or Entra device ID), or `DeviceName`, `ManagedDeviceName`, `Name` or `displayName`; IDs take precedence. Ambiguous names are skipped with a warning. Group input includes direct device members that also have an Intune managed-device record.

Results include device name and IDs, `BitLockerKeyPresent`, `NewestKeyCreatedDateTime`, and `EntraLastSignInDateTime` (the approximate Entra device sign-in activity, not the Intune sync time). The GUI displays dates as `yyyy-MM-dd HH:mm:ss` UTC; pipeline values remain date objects. Entra activity can be delayed or unavailable. If a key has an invalid creation date, its presence is still reported, but the newest date is left empty with a warning. The feature requests only BitLocker key metadata; it never requests or returns the recovery-key value. It uses delegated Microsoft Graph permissions through the toolbox's existing sign-in, not a separate app registration. Required scopes are `BitlockerKey.ReadBasic.All`, `DeviceManagementManagedDevices.Read.All`, and `Device.Read.All`; group input additionally requires `Group.Read.All` and `GroupMember.Read.All`.

The delegated caller must be the device's registered owner or have a supported Entra role for the BitLocker recovery-key list endpoint (for example Cloud Device Administrator, Helpdesk Administrator, Intune Service Administrator, Security Reader or Global Reader), in addition to the required consent. For details, see Microsoft's [List recoveryKeys permissions and behavior](https://learn.microsoft.com/en-us/graph/api/bitlocker-list-recoverykeys?view=graph-rest-1.0).

### Add Group Members

```powershell
.\Features\Add-MembersToAADGroup\Add-MembersToEntraGroup.ps1 -TargetGroupName 'Pilot Users' -MemberType Users -MemberNames 'user@example.com' -WhatIf -PassThru
```

Use `-MemberFile` instead of `-MemberNames` for file input. Remove `-WhatIf` only when ready to add memberships.

### Create Security Groups

```powershell
.\Features\Create-AADGroups\Create-EntraSecurityGroupsFromCsv.ps1 -CsvPath 'C:\Inputs\groups.csv' -PassThru
```

This command performs writes. It does not offer a WhatIf preview. The input is a semicolon-delimited CSV with `GroupName`, `Description`, and optional `MemberGroup` values. It retains existing group reuse and nested-membership behavior.

### Find Primary PCs

```powershell
.\Features\Get-PrimaryPCFromEntraUsers\Get-PrimaryPCFromEntraUsers.ps1 -UserPrincipalName 'user@example.com' -DeviceMode Latest -OutputPath 'C:\Reports\primary-pcs.csv' -NonInteractive -PassThru
.\Features\Get-PrimaryPCFromEntraUsers\Get-PrimaryPCFromEntraUsers.ps1 -GroupName 'Pilot Users' -DeviceMode All -OutputPath 'C:\Reports\all-pcs.csv' -NonInteractive -PassThru
.\Features\Get-PrimaryPCFromEntraUsers\Get-PrimaryPCFromEntraUsers.ps1 -UserPrincipalName 'user@example.com' -DeviceSource SignInLogs -DeviceMode Most -SignInDays 30 -OutputPath 'C:\Reports\most-used-pcs.csv' -NonInteractive -PassThru
.\Features\Get-PrimaryPCFromEntraUsers\Get-PrimaryPCFromEntraUsers.ps1 -CsvPath 'C:\Inputs\users.csv' -DeviceSource SignInLogs -DeviceMode All -SignInDays 14 -OutputPath 'C:\Reports\logged-on-pcs.csv' -NonInteractive -PassThru
```

Also accepts `-GroupId` and `-CsvPath`. The **User source** / input CSV selects users using `UserPrincipalName`; the separate **Entra import CSV output** contains unique discovered **device object IDs**, retaining the existing bulk-import header. GUI results and **Export results** retain the per-user/device report columns.

The GUI's **Device selection** offers:

- **Latest associated Intune-managed PC** (default; `-DeviceSource Entra -DeviceMode Latest`): the most recently active associated Intune-managed Windows PC.
- **All associated Windows PCs** (`-DeviceSource Entra -DeviceMode All`): all associated Windows devices, including unmanaged devices.
- **Most-used PCs (sign-in logs)** (`-DeviceSource SignInLogs -DeviceMode Most`): every eligible Windows PC tied for the highest successful Windows Sign In event count.
- **All PCs (sign-in logs)** (`-DeviceSource SignInLogs -DeviceMode All`): every eligible Windows PC once per user, ordered by count descending, then newest successful sign-in, then device ID. Tied Most results use the same ordering.

The sign-in choices ignore owned/registered relationships and count successful **Windows Sign In** application events with a device ID within **Sign-in lookback days** (`-SignInDays`, default 30; allowed 1-365). For either associated choice, **Check sign-ins if no associated PC qualifies** (`-SignInFallback`) optionally returns one eligible PC only when no associated device qualifies. Unlike sign-in choices, this fallback also counts failed events; it is hidden and cleared for sign-in choices.

Sign-in-only discovery resolves device registration IDs from logs against Entra for Windows validation, names and exportable object IDs. Missing/ambiguous devices and lookup failures are reported as warnings and skipped. The optional **Only devices in Intune** filter (`-OnlyIntuneDevices`) applies before selecting winners and requires `DeviceManagementManagedDevices.Read.All`. Without that filter, sign-in-only discovery can include unmanaged Windows PCs. Query failures and empty results never fall back to device ownership or console prompts.

The report's `Source` includes each device's event count. In sign-in-only mode, `LastActivity` is that user's newest successful Windows Sign In event on the selected PC, rather than the device-wide approximate activity used by Entra discovery. The result columns and unique device-ID output CSV format are unchanged.

Both sign-in-only discovery and optional fallback require `Microsoft.Graph.Reports`, delegated `AuditLog.Read.All`, appropriate access/consent and applicable Entra ID P1/P2 licensing. The signed-in account also needs an active Entra role that can read sign-in logs, such as Reports Reader, Global Reader or Security Reader. Before the first sign-in lookup, the script probes sign-in log access once. If Graph reports a missing role or P1/P2 license, then during the probe or the first lookup, one warning is shown and remaining sign-in lookups are skipped instead of failing for every user. Available history is limited by tenant log retention; increasing the lookback does not extend retention. These are observed Entra Windows Sign In events, **not a complete history of local Windows logons**. Sign-in-only discovery cannot be combined with `-SignInFallback` or `-DeviceMode Latest`; Entra discovery supports `Latest|All`, not `Most`.

### Device Last User(s)

```powershell
.\Features\Get-DevicesLastUser.ps1 -DeviceName 'PC1','PC2' -OutputPath 'C:\Reports\last-users.csv' -PassThru
.\Features\Get-DevicesLastUser.ps1 -GroupNameOrId 'Pilot Windows Devices' -OutputPath 'C:\Reports\last-users.csv' -PassThru
.\Features\Get-DevicesLastUser.ps1 -DeviceName 'PC1' -UserMode Most -OutputPath 'C:\Reports\most-users.csv' -PassThru
.\Features\Get-DevicesLastUser.ps1 -DeviceName 'PC1' -UserMode All -OutputPath 'C:\Reports\all-users.csv' -PassThru
.\Features\Get-DevicesLastUser.ps1 -DeviceName 'PC1' -ExtensionAttributeNumbers 1,5,15 -OutputPath 'C:\Reports\user-attributes.csv' -PassThru
```

The GUI's **User selection** maps to `-UserMode Latest|Most|All`:

- **Latest logged-on user** (default): the usable `usersLoggedOn` entry with the newest `lastLogOnDateTime`.
- **Most logged-on user(s)**: count each `userId` occurrence in `usersLoggedOn` and return every user tied for the highest count. This measures only the returned array, not complete historical sign-in frequency.
- **All logged-on users**: each distinct `userId` once per device, ordered by that user's newest logon, newest first. Most-mode ties use the same ordering.

Results and CSV exports retain the existing columns, with one row per selected device/user. `LastLoggedOnUserId` identifies that row's selected logged-on user, not necessarily the device's latest user in Most/All modes. Blank user IDs are ignored; all modes retain the primary-user fallback and missing-user reporting when no usable logged-on ID exists. A device with one usable entry produces the same result in every mode. GUI run-summary counts reflect result rows, which can exceed the number of devices.

Use the **User extension attribute columns (optional)** dropdown to check any combination of
`extensionAttribute1` through `extensionAttribute15` before running. The dropdown
stays open while you check several attributes and shows the selection when closed.
None are selected by default; **Reset** clears all selections. Selections apply to the
next run, not existing results, and are not saved across launches. The selected
columns are appended in numeric order to the output grid, report CSV, and
**Export results** CSV. With none selected, the existing report schema is unchanged.

The standalone equivalent is `-ExtensionAttributeNumbers 1,5,15` (each number must
be 1-15; duplicates are removed). Values come from the resolved user's Microsoft
Entra `onPremisesExtensionAttributes`, including when the report falls back to
the primary user. Unset attributes and missing users produce blank cells.
Profile/attribute lookup failures retain the row and core identity when available,
with details in `LookupError`, `LookupPhase` and the activity warnings. The
existing `User.Read.All` permission covers this read-only retrieval; this does not
modify user attributes or include other custom/directory extension types.

Use `-CsvPath` instead of device names for CSV input. `-GroupNameOrId` accepts a group object ID or an exact, unique display name. It includes direct device members that also have an Intune managed-device record; it does not expand user members or nested groups. Group input additionally requires the delegated `Device.Read.All`, `Group.Read.All` and `GroupMember.Read.All` permissions. The standalone script's existing no-input behavior scans all managed devices; the GUI continues to require explicit selection of that input mode.

### User Extension Attributes

```powershell
.\Features\ExtensionAttributes\Set-ExtensionAttribute.ps1 -UserPrincipalName 'user@example.com' -AttributeNumber 5 -Value 'Project' -NonInteractive -WhatIf -PassThru
.\Features\ExtensionAttributes\Set-ExtensionAttribute.ps1 -UserPrincipalName 'user@example.com' -AttributeNumber 5 -Clear -NonInteractive -WhatIf -PassThru
```

`-CsvPath` supports multiple users. Remove `-WhatIf` only when ready to set or clear values.

### User Authentication Methods

```powershell
.\Features\Get-UserAuthMethodReport.ps1
.\Features\Get-UserAuthMethodReport.ps1 -LogAnalyticsWorkspaceId '00000000-0000-0000-0000-000000000000' -RegistrationLookbackDays 730 -SignInLookbackDays 180
```

The GUI's **User Authentication Methods** page returns one row per Entra user to the existing results grid; use **Export results** to save CSV. The workspace ID is blank by default. Leave it blank to query Microsoft Graph only and avoid Azure sign-in and the Az modules. When supplied, the ID must be a workspace GUID; the feature signs in to Azure PowerShell for that tenant and queries the workspace.

The report includes Graph MFA/SSPR registration status, registered and preferred methods, per-method details, available Graph registration dates, and last successful sign-in. Graph only returns registration dates for some method types, so other methods may show **date unknown**. The first/last security-info registration audit events and last observed sign-in where a non-password factor succeeded are available only from Log Analytics. Their lookback windows default to 365 and 90 days respectively and accept 1-730 days; actual history depends on workspace retention and permissions. If Log Analytics is blank, unavailable, or a query fails, its columns show `N/A` and the activity log reports the reason.

Graph access requires delegated `User.Read.All`, `AuditLog.Read.All` and `UserAuthenticationMethod.Read.All`, plus an Entra role able to read other users' authentication methods. Log Analytics additionally requires `Az.Accounts`, `Az.OperationalInsights`, Azure sign-in, and Log Analytics Reader (or Data Reader) access to a workspace containing `AuditLogs` and `SigninLogs`. The feature is read-only and does not change user authentication methods.

### Device Cleanup

```powershell
$devices = .\Features\Invoke-EntraDeviceCleanup.ps1 -CsvPath 'C:\Inputs\devices.csv' -PassThru
.\Features\Invoke-EntraDeviceCleanup.ps1 -Action Delete -Device $devices[0] -ExpectedTenantId $devices[0].TenantId -AcknowledgeCloudDeletion -WhatIf -PassThru
# Stale Windows devices straight from Entra, or exact device names
$stale = .\Features\Invoke-EntraDeviceCleanup.ps1 -Source Entra -InactivityDays 90 -PassThru
$verified = .\Features\Invoke-EntraDeviceCleanup.ps1 -Source Entra -InactivityDays 90 -FullVerification -PassThru
$named = .\Features\Invoke-EntraDeviceCleanup.ps1 -Source Names -DeviceName 'PC-001','PC-002' -PassThru
.\Features\Invoke-EntraDeviceCleanup.ps1 -Action Disable -Device $stale -ExpectedTenantId $stale[0].TenantId -WhatIf -PassThru
```

The first command inspects devices. The second previews deletion for one inspected device. Before a real deletion, verify eligibility, tenant, administrator roles and required deletion scopes. `-SkipGraphConnect` can reuse a suitably consented session. Remove `-WhatIf` only for an intentional deletion; normal confirmation remains supported.

Deletion confirms linked Intune record removal, requests deletion of linked Autopilot registrations, waits ten seconds once after accepted requests, then deletes and confirms any remaining Entra object. Autopilot deregistration completion is not verified. If an Autopilot deletion request fails, Entra deletion is not attempted.

Default inspection uses only Entra data and needs `Device.Read.All`. **Verify Intune and Autopilot** in the GUI, or `-FullVerification` in the CLI, reads both inventories and verifies their linkage; it also needs `DeviceManagementManagedDevices.Read.All` and `DeviceManagementServiceConfig.Read.All`. Disable and deletion, including previews, always reload those inventories and revalidate linkage regardless of inspection mode. Real deletion requires `Directory.AccessAsUser.All`, `DeviceManagementManagedDevices.ReadWrite.All` and `DeviceManagementServiceConfig.ReadWrite.All`. In the GUI, uncheck **Preview only** and sign in to grant write permissions before deleting.

Device sources (GUI **Device source** / `-Source`):

- **CSV file** (`Csv`, default): devices listed in a CSV, as before.
- **Entra lookup** (`Entra`): Windows devices whose activity is older than `-InactivityDays` (default 90), plus devices with no activity date. Fast inspection uses only Entra approximate sign-in. Full verification uses the latest Entra sign-in or linked Intune sync. Autopilot registration is not required.
- **Device names** (`Names`): exact, case-insensitive display names, one per line. Every Entra device with a matching name is listed; unknown names are reported as not found.

Cleanup CSVs can identify devices with `DeviceName`/`displayName`, `deviceId`, `id`/`ObjectId`, or a serial-number column (`serialNumber`, `Serial Number`, or `Device Serial Number`). Serial numbers are resolved through Intune managed devices to the linked Entra device, so the CSV needs `DeviceManagementManagedDevices.Read.All`; the GUI requests this permission when it detects a serial-number column. A serial matching multiple Entra devices is rejected as ambiguous.

The GUI defaults to **Entra lookup**, with **Inactive for at least (days)** set to 90. The CLI default remains CSV. For every source, fast-mode **MDM / Intune** is Entra's `isManaged` MDM indicator, not proof of an Intune record; blank means unknown. **Autopilot** Yes/No reflects the presence or absence of the Entra `[ZTDId]:` marker, not a verified registration. Full verification displays actual linked-record matches. The status identifies unverified rows.

**Review before acting:** Fast-mode results can include devices with a recent Intune sync. Entra activity is approximate and can be updated infrequently. Action-time checks revalidate linkage and join type but do **not** enforce the inactivity threshold or require a device to be disabled first. Use full verification and review activity before selecting devices for disable or deletion. Microsoft recommends a disable/grace period and checking the management-system lifecycle before deleting devices; see [stale device guidance](https://learn.microsoft.com/en-us/entra/identity/devices/manage-stale-devices).

Cleanup activity reports inventory and processing timings and, in the GUI, the total time until results are loaded. Network latency, Graph paging and throttling affect actual tenant performance; offline timings do not guarantee a particular live duration.

**Disable selected** (`-Action Disable`) only sets the Entra device `accountEnabled` to false, then re-reads the device to confirm it. Intune and Autopilot records are untouched, already-disabled devices are skipped, and hybrid or unknown join types are blocked. It honours **Preview only**, asks for tenant confirmation, and needs `Directory.AccessAsUser.All` plus Cloud Device Administrator (or higher); the deletion acknowledgement is not required. Deletion does not require the device to be disabled first. A common flow is to load stale devices, disable them, and delete them after a grace period.

Cleanup retains its verification rules, hybrid-device restrictions, and cloud-deletion acknowledgement. It does not wipe devices or delete on-premises AD objects. The GUI retains preview-by-default, selection filtering, acknowledgement, tenant checks, and confirmation safeguards.

## Offline Validation

```powershell
pwsh.exe -NoProfile -STA -File .\Tests\Test-EntraToolbox.ps1
powershell.exe -NoProfile -STA -File .\Tests\Test-EntraToolbox.ps1
pwsh.exe -NoProfile -STA -File .\Tests\Test-HardwareOathTokens.ps1
powershell.exe -NoProfile -STA -File .\Tests\Test-HardwareOathTokens.ps1
pwsh.exe -NoProfile -STA -File .\Tests\Test-ManageHardwareOathTokens.ps1
powershell.exe -NoProfile -STA -File .\Tests\Test-ManageHardwareOathTokens.ps1
```

The suite uses mocked Graph commands, checks CLI results and CSV formats, exercises cleanup safeguards and background-worker behavior, and validates GUI layout/theme. It also copies the package to a temporary path containing spaces, launches it from another working directory, and checks an explicit `-ScriptsRoot` override. Test windows close automatically and temporary data is removed. No live tenant operations are performed.

To construct the interface without showing a window, importing Graph, or probing the connection, use `-ValidateOnly`. The test suite also validates this entry point and mocked startup connection detection. Production Graph workflows require separate testing with an authorized tenant.