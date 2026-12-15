<#
.SYNOPSIS
    Previews or uploads hardware OATH tokens from a CSV file.
.DESCRIPTION
    Token secrets are used only for the Graph request and are not returned in results.
    Graph hardware OATH device creation is a beta API.
.PARAMETER Action
    Preview validates input locally; Upload creates selected tokens.
.PARAMETER ExpectedFingerprint
    Fingerprint returned by Preview; Upload rejects a changed input file.
.PARAMETER SelectedRows
    Row numbers returned by Preview for tokens to upload.
.PARAMETER ExpectedTenantId
    Confirmed tenant ID; Upload refuses a different Graph tenant.
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][ValidateSet('Preview','Upload')][string]$Action,
    [Parameter(Mandatory)][string]$InputPath,
    [string]$Manufacturer,
    [string]$Model,
    [ValidateSet('', '30', '60')][string]$Interval,
    [ValidateSet('', 'hmacsha1', 'hmacsha256')][string]$HashFunction,
    [string]$ExpectedFingerprint,
    [int[]]$SelectedRows,
    [string]$ExpectedTenantId,
    [switch]$SkipGraphConnect,
    [switch]$PassThru
)

function Get-OathCsvRows {
    param([byte[]]$Bytes)
    Add-Type -AssemblyName Microsoft.VisualBasic
    $text = [Text.UTF8Encoding]::new($false, $true).GetString($Bytes).TrimStart([char]0xFEFF)
    $candidates = @()
    foreach ($delimiter in @(',', ';')) {
        $reader = [IO.StringReader]::new($text)
        $parser = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($reader)
        try {
            $parser.TextFieldType = [Microsoft.VisualBasic.FileIO.FieldType]::Delimited
            $parser.SetDelimiters($delimiter)
            $parser.HasFieldsEnclosedInQuotes = $true
            $header = @($parser.ReadFields() | ForEach-Object { ($_ -replace '[^a-zA-Z0-9]', '').ToLowerInvariant() })
            if (($header | Where-Object { $_ -in @('serialnumber','serial','sn') }) -and
                ($header | Where-Object { $_ -in @('secretkey','secret','seed','key') })) { $candidates += $delimiter }
        } catch [Microsoft.VisualBasic.FileIO.MalformedLineException] {
            continue
        } finally { $parser.Dispose(); $reader.Dispose() }
    }
    if ($candidates.Count -ne 1) { throw 'CSV delimiter or required serial and secret headers could not be determined unambiguously.' }
    $reader = [IO.StringReader]::new($text)
    $parser = [Microsoft.VisualBasic.FileIO.TextFieldParser]::new($reader)
    try {
        $parser.TextFieldType = [Microsoft.VisualBasic.FileIO.FieldType]::Delimited
        $parser.SetDelimiters($candidates[0])
        $parser.HasFieldsEnclosedInQuotes = $true
        $number = 0
        while (-not $parser.EndOfData) {
            $number++
            $values = @($parser.ReadFields())
            $cells = @{}
            for ($i = 0; $i -lt $values.Count; $i++) {
                $cells[$i + 1] = [pscustomobject]@{ Text=[string]$values[$i] }
            }
            [pscustomobject]@{ Number=$number; Cells=$cells }
        }
    } finally { $parser.Dispose(); $reader.Dispose() }
}

function Get-OathColumnMap {
    param($Header)
    $aliases = @{
        Serial=@('serialnumber','serial','sn'); Secret=@('secretkey','secret','seed','key')
        Manufacturer=@('manufacturer'); Model=@('model'); Interval=@('timeintervalinseconds','interval','period')
        Hash=@('hashfunction','hash','algorithm')
    }
    $map = @{}
    foreach ($column in $Header.Cells.Keys) {
        $name = ($Header.Cells[$column].Text -replace '[^a-zA-Z0-9]', '').ToLowerInvariant()
        foreach ($key in $aliases.Keys) {
            if ($name -in $aliases[$key]) {
                if ($map.ContainsKey($key)) { throw "Duplicate $key column in the input header." }
                $map[$key] = $column
            }
        }
    }
    if (-not $map.ContainsKey('Serial') -or -not $map.ContainsKey('Secret')) { throw 'The input requires serial number and secret key columns.' }
    return $map
}

function Get-OathCell {
    param($Row, $Map, [string]$Name)
    if ($Map.ContainsKey($Name) -and $Row.Cells.ContainsKey($Map[$Name])) { return $Row.Cells[$Map[$Name]] }
    return [pscustomobject]@{ Text='' }
}

if (-not (Test-Path -LiteralPath $InputPath -PathType Leaf)) { throw 'The token input file does not exist.' }
$extension = [IO.Path]::GetExtension($InputPath).ToLowerInvariant()
if ($extension -ne '.csv') { throw 'Choose a CSV file.' }
try { $bytes = [IO.File]::ReadAllBytes($InputPath) } catch { throw 'The token file could not be read.' }
try {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { $fingerprint = [BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-','') } finally { $sha.Dispose() }
    if ($Action -eq 'Upload' -and (-not $ExpectedFingerprint -or $fingerprint -ne $ExpectedFingerprint)) {
        throw 'The input file changed since preview. Preview it again before uploading.'
    }
    try {
        $rows = @(Get-OathCsvRows $bytes)
    } catch {
        if ($_.Exception.Message -eq 'CSV delimiter or required serial and secret headers could not be determined unambiguously.') {
            throw 'CSV delimiter or required serial and secret headers could not be determined unambiguously.'
        }
        throw 'The input could not be parsed. Check its delimiter and CSV format.'
    }
    if ($rows.Count -lt 2) { throw 'The input must contain headers and at least one token row.' }
    $map = Get-OathColumnMap $rows[0]
    $tokens = [Collections.Generic.List[object]]::new()
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    for ($i = 1; $i -lt $rows.Count; $i++) {
        $row = $rows[$i]
        if (-not @($row.Cells.Values | Where-Object { -not [string]::IsNullOrWhiteSpace($_.Text) }).Count) { continue }
        $serialCell = Get-OathCell $row $map 'Serial'; $secretCell = Get-OathCell $row $map 'Secret'
        $serial = $serialCell.Text.Trim(); $secret = $secretCell.Text.Trim()
        $mfr = (Get-OathCell $row $map 'Manufacturer').Text.Trim(); if (-not $mfr) { $mfr = $Manufacturer.Trim() }
        $modelValue = (Get-OathCell $row $map 'Model').Text.Trim(); if (-not $modelValue) { $modelValue = $Model.Trim() }
        $period = (Get-OathCell $row $map 'Interval').Text.Trim(); if (-not $period) { $period = $Interval }
        $hash = (Get-OathCell $row $map 'Hash').Text.Trim().ToLowerInvariant(); if (-not $hash) { $hash = $HashFunction }
        $issues = [Collections.Generic.List[string]]::new()
        if (-not $serial) { $issues.Add('Serial is required.') }
        if (-not $secret) { $issues.Add('Secret is required.') }
        if (-not $mfr) { $issues.Add('Manufacturer is required.') }
        if (-not $modelValue) { $issues.Add('Model is required.') }
        if ($period -notin @('30','60')) { $issues.Add('Interval must be 30 or 60.') }
        if ($hash -notin @('hmacsha1','hmacsha256')) { $issues.Add('Hash must be hmacsha1 or hmacsha256.') }
        if ($serial -and -not $seen.Add($serial)) { $issues.Add('Duplicate serial in input.') }
        $tokens.Add([pscustomobject]@{ Row=$row.Number; Serial=$serial; Secret=$secret; Manufacturer=$mfr; Model=$modelValue; Interval=$period; Hash=$hash; Issues=($issues -join ' ') })
    }
    if (-not $tokens.Count) { throw 'The input contains no token rows.' }
    if ($Action -eq 'Preview') {
        foreach ($token in $tokens) {
            [pscustomobject]@{ Include=(-not [bool]$token.Issues); Row=$token.Row; SerialNumber=$token.Serial; Manufacturer=$token.Manufacturer; Model=$token.Model; Interval=$token.Interval; Hash=$token.Hash; Status=$(if ($token.Issues) { "Invalid: $($token.Issues)" } else { 'Ready' }); Fingerprint=$fingerprint }
        }
        return
    }
    if (@($tokens | Where-Object Issues).Count) { throw 'The file contains invalid rows. Correct the input and preview it again.' }
    if (-not $SelectedRows.Count -or @($SelectedRows | Select-Object -Unique).Count -ne $SelectedRows.Count) { throw 'Select at least one distinct token row.' }
    $selected = @($tokens | Where-Object { $_.Row -in $SelectedRows })
    if ($selected.Count -ne $SelectedRows.Count) { throw 'The selected rows do not match the preview. Preview again.' }
    $scope = 'Policy.ReadWrite.AuthenticationMethod'
    if (-not $SkipGraphConnect) { Connect-MgGraph -Scopes $scope -NoWelcome -ErrorAction Stop | Out-Null }
    $context = Get-MgContext
    if (-not $context -or $scope -notin $context.Scopes -or -not $ExpectedTenantId -or $context.TenantId -ne $ExpectedTenantId) { throw 'A Graph session with the required permission in the confirmed tenant is required.' }
    $environment = [Microsoft.Graph.PowerShell.Authentication.GraphSession]::Instance.Environment
    if (-not $environment -or $environment.GraphEndpoint -notmatch '^https://graph\.microsoft\.com/?$' -or
        $environment.AzureADEndpoint -notmatch '^https://login\.microsoftonline\.com/?$') {
        throw 'Hardware OATH requires a healthy global Microsoft Graph session. Sign out and sign in again.'
    }
    $previousRequestContext = Get-MgRequestContext -ErrorAction Stop
    try {
        $null = Set-MgRequestContext -MaxRetry 0 -WhatIf:$false -Confirm:$false -ErrorAction Stop
        foreach ($token in $selected) {
            if (-not $PSCmdlet.ShouldProcess($token.Serial, 'Upload unassigned hardware OATH token')) {
                [pscustomobject]@{ Row=$token.Row; SerialNumber=$token.Serial; Status='Preview'; Detail='No upload performed.' }
                continue
            }
            $body = @{ serialNumber=$token.Serial; secretKey=$token.Secret; manufacturer=$token.Manufacturer; model=$token.Model; timeIntervalInSeconds=[int]$token.Interval; hashFunction=$token.Hash } | ConvertTo-Json -Compress
            try {
                # Absolute request URLs can corrupt the Graph SDK session environment.
                $null = Invoke-MgGraphRequest -Method POST -Uri '/beta/directory/authenticationMethodDevices/hardwareOathDevices' -Body $body -ContentType 'application/json' -Debug:$false -Verbose:$false -ErrorAction Stop
                [pscustomobject]@{ Row=$token.Row; SerialNumber=$token.Serial; Status='Created'; Detail='Token uploaded unassigned.' }
            } catch {
                $httpStatus = 0
                if ($_.Exception.Response -and $_.Exception.Response.StatusCode) { $httpStatus = [int]$_.Exception.Response.StatusCode }
                elseif ($_.Exception.ResponseStatusCode) { $httpStatus = [int]$_.Exception.ResponseStatusCode }
                $detail = switch ($httpStatus) {
                    400 { 'Graph rejected the token data (HTTP 400).' }
                    401 { 'Graph authentication failed (HTTP 401).' }
                    403 { 'Graph denied access; check the permission and administrator role (HTTP 403).' }
                    409 { 'Graph reported a conflict, such as an existing token (HTTP 409).' }
                    429 { 'Graph throttled the request (HTTP 429).' }
                    default { 'Request outcome is uncertain. Check tenant inventory before retrying.' }
                }
                $status = if ($httpStatus -in @(400,401,403,409,429)) { 'Failed' } else { 'Failed: outcome unknown' }
                [pscustomobject]@{ Row=$token.Row; SerialNumber=$token.Serial; Status=$status; Detail=$detail }
            } finally { $body = $null }
        }
    } finally {
        $null = Set-MgRequestContext -MaxRetry $previousRequestContext.MaxRetry -WhatIf:$false -Confirm:$false -ErrorAction Stop
    }
} catch {
    if ($_.Exception -is [Management.Automation.PipelineStoppedException]) { throw }
    $safeErrors = @(
        'The input file changed since preview. Preview it again before uploading.',
        'CSV delimiter or required serial and secret headers could not be determined unambiguously.',
        'The input could not be parsed. Check its delimiter and CSV format.',
        'The input must contain headers and at least one token row.',
        'The input requires serial number and secret key columns.',
        'The input contains no token rows.',
        'The file contains invalid rows. Correct the input and preview it again.',
        'Select at least one distinct token row.',
        'The selected rows do not match the preview. Preview again.',
        'A Graph session with the required permission in the confirmed tenant is required.',
        'Hardware OATH requires a healthy global Microsoft Graph session. Sign out and sign in again.'
    )
    $message = $_.Exception.Message
    if ($message -in $safeErrors -or $message -match '^Duplicate (Serial|Secret|Manufacturer|Model|Interval|Hash) column in the input header\.$') { throw $message }
    if ($Action -eq 'Upload') { throw 'Token upload failed; some requests may have completed. Check the tenant inventory before retrying.' }
    throw 'Token operation failed. Check the input, Graph connection and permissions.'
} finally {
    [Array]::Clear($bytes, 0, $bytes.Length)
}
