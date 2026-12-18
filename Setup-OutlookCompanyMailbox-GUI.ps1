#Requires -Version 5.1
<#
.SYNOPSIS
    GUI for setting up a new company email account in Outlook classic (PST + folders + CC rule).

.DESCRIPTION
    Same logic as Setup-OutlookCompanyMailbox.ps1, with a WinForms window. Two modes:

    Mode 1 - "New company profile":
      Creates a new Outlook profile named after the company code (e.g. ACME) containing:
        - a POP3 account with the email address and servers
        - a PST file on the partition you pick, which is the Delivery Location for the account
      It uses a PRF file + outlook.exe /importprf (the Microsoft-supported way).
      Your current profile is not touched, and the Windows default profile is not changed.
      Important: a PRF file cannot carry the password (Microsoft blocks that). The script tries to
      write the password into the new profile encrypted with DPAPI (the same way Outlook does it
      when you tick "Remember password"). If Outlook asks the first time, type it once and tick it.

    Mode 2 - "Add to the current Outlook profile":
      Exactly the old script: the PST + the rule + the server copy settings.
      The password is not used here, because the account must already be added in Outlook.

    No password is written to any file or to the log. The password stays in memory only.

.EXAMPLE
    .\Setup-OutlookCompanyMailbox-GUI.bat
    (double-click the .bat, or run the .ps1 from PowerShell)

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\Setup-OutlookCompanyMailbox-GUI-EN.ps1 -SelfTest
    Quick logic check with no window (for testing).

.NOTES
    Windows PowerShell 5.1+ / Outlook classic (Office 2016/2019/2021).
    Details and limits in README.md
#>

[CmdletBinding()]
param(
    [switch]$SelfTest
)

$ErrorActionPreference = 'Stop'
$Inv = [System.Globalization.CultureInfo]::InvariantCulture
$script:LogSink = $null
$script:Busy = $false
$script:ManualSteps = New-Object System.Collections.ArrayList
$script:Problems = New-Object System.Collections.ArrayList
$script:StartedOutlook = $false
$script:OutlookWasRunning = $false

try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

# ----------------------------------------------------------------------------
# Logging: the same helpers write to the console or to the window
# ----------------------------------------------------------------------------

function Write-Ui {
    param(
        [string]$Text,
        [string]$Level = 'info'
    )
    if ($script:LogSink) {
        & $script:LogSink $Text $Level
        return
    }
    switch ($Level) {
        'ok' { Write-Host ('[OK]   ' + $Text) -ForegroundColor Green }
        'warn' { Write-Host ('[WARN] ' + $Text) -ForegroundColor Yellow }
        'bad' { Write-Host ('[FAIL] ' + $Text) -ForegroundColor Red }
        'section' { Write-Host ''; Write-Host ('== ' + $Text + ' ==') -ForegroundColor Cyan }
        default { Write-Host $Text }
    }
}

function Write-Section { param([string]$Title) Write-Ui -Text $Title -Level 'section' }
function Write-Ok { param([string]$Message) Write-Ui -Text $Message -Level 'ok' }
function Write-Warn { param([string]$Message) Write-Ui -Text $Message -Level 'warn' }
function Write-Bad { param([string]$Message) Write-Ui -Text $Message -Level 'bad' }
function Write-Info { param([string]$Message) Write-Ui -Text $Message -Level 'info' }

function Stop-Ui {
    param([string]$Message)
    $ex = New-Object System.Exception($Message)
    $ex.Data['UiStop'] = $true
    throw $ex
}

function Add-Problem { param([string]$Message) [void]$script:Problems.Add($Message) }
function Add-ManualStep { param([string]$Message) [void]$script:ManualSteps.Add($Message) }

# ----------------------------------------------------------------------------
# Helpers (same logic as before)
# ----------------------------------------------------------------------------

function Join-WinPath {
    param(
        [string]$Parent,
        [string]$Child
    )
    $p = $Parent.Trim()
    if ($p.EndsWith('\') -or $p.EndsWith('/')) { $p = $p.Substring(0, $p.Length - 1) }
    $c = $Child.Trim()
    if ($c.StartsWith('\') -or $c.StartsWith('/')) { $c = $c.Substring(1) }
    return ($p + '\' + $c)
}

function Get-NormalizedEmail {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    $v = $Value.Trim().ToLowerInvariant()
    if ($v -match '^[^@\s]+@[^@\s]+\.[^@\s]+$') { return $v }
    return $null
}

function Get-EmailDomain {
    param([string]$EmailAddress)
    if ([string]::IsNullOrWhiteSpace($EmailAddress)) { return '' }
    $parts = $EmailAddress.Trim().ToLowerInvariant() -split '@'
    if ($parts.Count -lt 2) { return '' }
    return $parts[1]
}

function Get-DefaultCompanyCode {
    param([string]$EmailAddress)
    $domain = Get-EmailDomain -EmailAddress $EmailAddress
    if ([string]::IsNullOrWhiteSpace($domain)) { return '' }
    $firstLabel = ($domain -split '\.')[0]
    if ([string]::IsNullOrWhiteSpace($firstLabel)) { return '' }
    $code = $firstLabel.ToUpperInvariant()
    if ($code.Length -gt 3) { $code = $code.Substring(0, 3) }
    return $code
}

function Test-CompanyCode {
    param([string]$Code)
    if ([string]::IsNullOrWhiteSpace($Code)) { return $false }
    return ($Code.Trim() -match '^[A-Za-z0-9]{1,10}$')
}

function Get-PstBaseName {
    param(
        [string]$EmailAddress,
        [string]$Code,
        [datetime]$Now
    )
    $localPart = ($EmailAddress -split '@')[0]
    $firstName = ($localPart -split '\.')[0]
    $firstName = ($firstName -replace '[\\/:*?"<>|\s]', '')
    if ([string]::IsNullOrWhiteSpace($firstName)) { $firstName = 'mailbox' }
    $stamp = $Now.ToString('MM-yyyy', $Inv)
    return ('{0} {1} {2}' -f $firstName, $Code, $stamp)
}

function Get-DomainFolderName {
    param(
        [string]$EmailAddress,
        [string]$Override
    )
    if (-not [string]::IsNullOrWhiteSpace($Override)) {
        $name = ($Override.Trim() -replace '[\\/:*?"<>|]', '')
        if (-not [string]::IsNullOrWhiteSpace($name)) { return $name }
    }
    $domain = Get-EmailDomain -EmailAddress $EmailAddress
    return ($domain -replace '[\\/:*?"<>|]', '')
}

function Format-DriveLabel {
    param(
        [string]$Letter,
        [double]$FreeBytes
    )
    $gb = $FreeBytes / 1GB
    if ($gb -ge 10) { $freeText = [string][math]::Round($gb, 0) }
    else { $freeText = [string][math]::Round($gb, 1) }
    return ('{0}: — {1} GB free' -f $Letter, $freeText)
}

function Get-LocalDrives {
    $drives = New-Object System.Collections.ArrayList
    $disks = @()
    try {
        $disks = @(Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType=3' -ErrorAction Stop)
    }
    catch {
        $disks = @()
    }
    foreach ($d in $disks) {
        $letter = ([string]$d.DeviceID).TrimEnd(':')
        if ([string]::IsNullOrWhiteSpace($letter)) { continue }
        $free = 0
        try { $free = [double]$d.FreeSpace } catch { $free = 0 }
        $total = 0
        try { $total = [double]$d.Size } catch { $total = 0 }
        $label = ''
        try { $label = [string]$d.VolumeName } catch { $label = '' }
        [void]$drives.Add([pscustomobject]@{
                Letter     = $letter
                FreeBytes  = $free
                TotalBytes = $total
                Label      = $label
            })
    }
    return @($drives | Sort-Object -Property Letter)
}

function Select-DefaultDriveIndex {
    param(
        [object[]]$Drives,
        [double]$MinFreeBytes = 2GB
    )
    if (-not $Drives -or $Drives.Count -eq 0) { return -1 }
    for ($i = 0; $i -lt $Drives.Count; $i++) {
        if ([double]$Drives[$i].FreeBytes -ge $MinFreeBytes) { return $i }
    }
    return 0
}

function Test-SamePath {
    param(
        [string]$PathA,
        [string]$PathB
    )
    if ([string]::IsNullOrWhiteSpace($PathA) -or [string]::IsNullOrWhiteSpace($PathB)) { return $false }
    try {
        $a = [System.IO.Path]::GetFullPath($PathA)
        $b = [System.IO.Path]::GetFullPath($PathB)
    }
    catch {
        $a = $PathA
        $b = $PathB
    }
    return ($a.TrimEnd('\') -ieq $b.TrimEnd('\'))
}

# ----------------------------------------------------------------------------
# Outlook: path, state and COM
# ----------------------------------------------------------------------------

function Get-OutlookExePath {
    $candidates = New-Object System.Collections.ArrayList
    foreach ($key in @(
            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE'
        )) {
        try {
            $props = Get-ItemProperty -Path $key -ErrorAction Stop
            if ($props -and $props.'(default)') { [void]$candidates.Add([string]$props.'(default)') }
        }
        catch { }
    }
    foreach ($base in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if ([string]::IsNullOrWhiteSpace($base)) { continue }
        foreach ($sub in @('Microsoft Office\root\Office16', 'Microsoft Office\Office16', 'Microsoft Office\root\Office15', 'Microsoft Office\Office15', 'Microsoft Office\Office14')) {
            [void]$candidates.Add((Join-WinPath -Parent $base -Child ($sub + '\OUTLOOK.EXE')))
        }
    }
    foreach ($path in $candidates) {
        if ([string]::IsNullOrWhiteSpace($path)) { continue }
        if (Test-Path -LiteralPath $path) { return $path }
    }
    return $null
}

function Test-OutlookRunning {
    return (@(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue).Count -gt 0)
}

function Test-NewOutlookSigns {
    $signs = New-Object System.Collections.ArrayList
    $prefKeys = @(
        'HKCU:\Software\Microsoft\Office\16.0\Outlook\Preferences',
        'HKCU:\Software\Microsoft\Office\Outlook\Preferences'
    )
    foreach ($key in $prefKeys) {
        if (-not (Test-Path -LiteralPath $key)) { continue }
        $props = Get-ItemProperty -Path $key -ErrorAction SilentlyContinue
        if (-not $props) { continue }
        if ($props.PSObject.Properties.Name -contains 'UseNewOutlook') {
            if ([int]$props.UseNewOutlook -eq 1) {
                [void]$signs.Add('New Outlook is enabled in Outlook settings (UseNewOutlook=1)')
            }
        }
    }
    if (@(Get-Process -Name 'olk' -ErrorAction SilentlyContinue).Count -gt 0) {
        [void]$signs.Add('New Outlook (olk.exe) is running right now')
    }
    return $signs
}

function Get-MapiNamespace {
    param($Outlook)
    $ns = $Outlook.GetNamespace('MAPI')
    try { $ns.Logon() } catch { }
    return $ns
}

function Close-OutlookIfWeStartedIt {
    param(
        $Outlook,
        $Namespace
    )
    if ($null -ne $Namespace) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Namespace) } catch { }
    }
    if ($null -ne $Outlook) {
        if ($script:StartedOutlook) {
            try { $Outlook.Quit() } catch { }
        }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Outlook) } catch { }
    }
    try { [GC]::Collect() } catch { }
    try { [GC]::WaitForPendingFinalizers() } catch { }
}

function Get-StoreByFilePath {
    param(
        $Namespace,
        [string]$Path
    )
    foreach ($store in $Namespace.Stores) {
        $fp = $null
        try { $fp = $store.FilePath } catch { $fp = $null }
        if ($fp -and (Test-SamePath -PathA $fp -PathB $Path)) { return $store }
    }
    return $null
}

function Get-OutlookAccount {
    param(
        $Namespace,
        [string]$EmailAddress
    )
    foreach ($acc in $Namespace.Accounts) {
        $smtp = $null
        try { $smtp = $acc.SmtpAddress } catch { $smtp = $null }
        $user = $null
        try { $user = $acc.UserName } catch { $user = $null }
        if ($smtp -and ($smtp -ieq $EmailAddress)) { return $acc }
        if ($user -and ($user -ieq $EmailAddress)) { return $acc }
    }
    return $null
}

function Get-AccountTypeName {
    param($Account)
    $t = -1
    try { $t = [int]$Account.AccountType } catch { $t = -1 }
    switch ($t) {
        0 { return 'Exchange' }
        1 { return 'IMAP' }
        2 { return 'POP3' }
        3 { return 'HTTP' }
        4 { return 'Exchange ActiveSync' }
        default { return ('Other(' + $t + ')') }
    }
}

function Get-StoreFilePathOrEmpty {
    param($Store)
    $fp = $null
    try { $fp = $Store.FilePath } catch { $fp = $null }
    if ($null -eq $fp) { return '' }
    return [string]$fp
}

function Connect-PstStore {
    param(
        $Namespace,
        [string]$FolderPath,
        [string]$BaseName
    )

    $directPath = Join-WinPath -Parent $FolderPath -Child ($BaseName + '.pst')
    $attached = Get-StoreByFilePath -Namespace $Namespace -Path $directPath
    if ($attached) {
        return [pscustomobject]@{ Store = $attached; Path = $directPath; Action = 'reused' }
    }

    for ($i = 1; $i -le 10; $i++) {
        $suffix = ''
        if ($i -gt 1) { $suffix = ' (' + $i + ')' }
        $candidate = Join-WinPath -Parent $FolderPath -Child ($BaseName + $suffix + '.pst')

        $attached = Get-StoreByFilePath -Namespace $Namespace -Path $candidate
        if ($attached) {
            return [pscustomobject]@{ Store = $attached; Path = $candidate; Action = 'reused' }
        }

        $existedBefore = Test-Path -LiteralPath $candidate
        try {
            $Namespace.AddStore($candidate)
        }
        catch {
            if ($i -eq 10) { throw }
            continue
        }

        $store = Get-StoreByFilePath -Namespace $Namespace -Path $candidate
        if ($store) {
            $action = 'created'
            if ($existedBefore) { $action = 'reused-file' }
            return [pscustomobject]@{ Store = $store; Path = $candidate; Action = $action }
        }
    }

    throw ('Could not add the PST file: ' + $directPath)
}

function Get-RulesCollection {
    param(
        $Namespace,
        $Account
    )
    $store = $null
    try { $store = $Account.DeliveryStore } catch { $store = $null }
    if (-not $store) { $store = $Namespace.DefaultStore }
    return [pscustomobject]@{ Store = $store; Rules = $store.GetRules() }
}

function Remove-RuleByName {
    param(
        $Rules,
        [string]$RuleName
    )
    for ($i = $Rules.Count; $i -ge 1; $i--) {
        if ($Rules.Item($i).Name -eq $RuleName) {
            $Rules.Remove($i)
        }
    }
}

function New-OutgoingRule {
    param(
        $Rules,
        $Account,
        [string]$RuleName
    )
    $rule = $null
    $scoped = $false
    try {
        $rule = $Rules.Create($RuleName, 1, $Account)
        $scoped = $true
    }
    catch {
        $rule = $Rules.Create($RuleName, 1)
    }

    try {
        $rule.Conditions.Account.Enabled = $true
        $rule.Conditions.Account.Account = $Account
        $scoped = $true
    }
    catch {
        # Some account types do not accept this condition.
    }

    if (-not $scoped) {
        # No account scoping: an open rule would CC every outgoing message from every account.
        # Better to fail clearly than to do the wrong thing on another account.
        Remove-RuleByName -Rules $Rules -RuleName $RuleName
        $Rules.Save()
        throw ('Could not scope the rule to account ' + $Account.SmtpAddress + ', so I will not create an open rule for all accounts. Create it once manually: Rules > Manage Rules > New Rule.')
    }

    return $rule
}

function Set-CcSelfRule {
    param(
        $Namespace,
        $Account,
        [string]$RuleName,
        [string]$EmailAddress
    )
    $rulesInfo = Get-RulesCollection -Namespace $Namespace -Account $Account
    $rules = $rulesInfo.Rules
    Remove-RuleByName -Rules $rules -RuleName $RuleName

    $rule = New-OutgoingRule -Rules $rules -Account $Account -RuleName $RuleName
    $rule.Actions.Cc.Enabled = $true
    $null = $rule.Actions.Cc.Recipients.Add($EmailAddress)
    $rule.Enabled = $true
    $rules.Save()
    return $rule
}

function Set-CopySentRule {
    param(
        $Namespace,
        $Account,
        [string]$RuleName,
        $TargetFolder
    )
    $rulesInfo = Get-RulesCollection -Namespace $Namespace -Account $Account
    $rules = $rulesInfo.Rules
    Remove-RuleByName -Rules $rules -RuleName $RuleName

    $rule = New-OutgoingRule -Rules $rules -Account $Account -RuleName $RuleName
    $rule.Actions.CopyToFolder.Enabled = $true
    $rule.Actions.CopyToFolder.Folder = $TargetFolder
    $rule.Enabled = $true
    $rules.Save()
    return $rule
}

# ----------------------------------------------------------------------------
# Outlook profile in the registry (POP3 account and server copy settings)
# ----------------------------------------------------------------------------

function Get-ProfileRootPaths {
    param([string]$ProfileName)
    $roots = New-Object System.Collections.ArrayList
    foreach ($ver in @('16.0', '15.0', '14.0')) {
        [void]$roots.Add('HKCU:\Software\Microsoft\Office\' + $ver + '\Outlook\Profiles\' + $ProfileName)
    }
    [void]$roots.Add('HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem\Profiles\' + $ProfileName)
    return @($roots)
}

function Test-OutlookProfileExists {
    param([string]$ProfileName)
    if ([string]::IsNullOrWhiteSpace($ProfileName)) { return $false }
    foreach ($root in (Get-ProfileRootPaths -ProfileName $ProfileName)) {
        if (Test-Path -LiteralPath $root) { return $true }
    }
    return $false
}

function Get-Pop3AccountKey {
    param(
        [string]$ProfileName,
        [string]$EmailAddress
    )
    if ([string]::IsNullOrWhiteSpace($ProfileName)) { return $null }
    $localPart = ''
    if (-not [string]::IsNullOrWhiteSpace($EmailAddress)) { $localPart = ($EmailAddress -split '@')[0] }
    $found = New-Object System.Collections.ArrayList

    foreach ($root in (Get-ProfileRootPaths -ProfileName $ProfileName)) {
        if (-not (Test-Path -LiteralPath $root)) { continue }
        $children = @()
        try { $children = @(Get-ChildItem -LiteralPath $root -Recurse -ErrorAction SilentlyContinue) } catch { $children = @() }
        foreach ($child in $children) {
            $props = $null
            try { $props = Get-ItemProperty -LiteralPath $child.PSPath -ErrorAction Stop } catch { continue }
            if (-not $props) { continue }
            $names = @($props.PSObject.Properties.Name)
            if ($names -notcontains 'POP3 Server') { continue }

            $candidates = New-Object System.Collections.ArrayList
            foreach ($valueName in @('POP3 User', 'POP3 User Name', 'Email', 'Account Name', 'POP3 Display Name')) {
                if ($names -contains $valueName) {
                    try { [void]$candidates.Add([string]$props.$valueName) } catch { }
                }
            }
            $matched = $false
            foreach ($value in $candidates) {
                if ([string]::IsNullOrWhiteSpace($value)) { continue }
                if ($value -ieq $EmailAddress) { $matched = $true; break }
                if ($localPart -and ($value -ieq $localPart)) { $matched = $true; break }
            }

            $values = @{}
            foreach ($name in @('Leave Mail On Server', 'Remove Mail', 'Remove Mail After', 'POP3 Server', 'POP3 User', 'POP3 User Name', 'POP3 Port')) {
                if ($names -contains $name) {
                    try { $values[$name] = $props.$name } catch { }
                }
            }

            $entry = [pscustomobject]@{
                KeyPath  = $child.PSPath
                RegPath  = [string]$child.Name
                Values   = $values
                AllNames = $names
            }
            if ($matched) { return $entry }
            [void]$found.Add($entry)
        }
    }

    # No match by email: use the only account when there is exactly one POP3 account.
    if ($found.Count -eq 1) { return $found[0] }
    return $null
}

function Get-ServerCopyPlan {
    param(
        [hashtable]$CurrentValues,
        [string]$Mode,
        [int]$Days
    )
    $changes = New-Object System.Collections.ArrayList
    $missing = New-Object System.Collections.ArrayList

    if ($Mode -eq 'Skip') {
        return [pscustomobject]@{ Skip = $true; Changes = @(); Missing = @() }
    }

    $wanted = [ordered]@{ 'Leave Mail On Server' = 1 }
    if ($Mode -eq 'LeaveForever') {
        if ($CurrentValues.ContainsKey('Remove Mail')) { $wanted['Remove Mail'] = 0 }
    }
    if ($Mode -eq 'LeaveAndRemove') {
        if ($CurrentValues.ContainsKey('Remove Mail After')) {
            $wanted['Remove Mail'] = 1
            $wanted['Remove Mail After'] = $Days
        }
        else {
            [void]$missing.Add('Remove Mail After')
            if ($CurrentValues.ContainsKey('Remove Mail')) { [void]$missing.Add('Remove Mail') }
        }
    }

    foreach ($key in $wanted.Keys) {
        if (-not $CurrentValues.ContainsKey($key)) {
            [void]$missing.Add($key)
            continue
        }
        if ([int]$CurrentValues[$key] -ne [int]$wanted[$key]) {
            [void]$changes.Add([pscustomobject]@{ Name = $key; Value = [int]$wanted[$key] })
        }
    }

    return [pscustomobject]@{ Skip = $false; Changes = @($changes); Missing = @($missing) }
}

function Set-ServerCopySettings {
    param(
        [string]$ProfileName,
        [string]$EmailAddress,
        [string]$Mode,
        [int]$Days,
        [bool]$CanWrite
    )

    $result = [pscustomobject]@{
        Status     = 'manual'
        Detail     = ''
        BackupPath = ''
        Leave      = $null
        RemoveDays = $null
        Missing    = @()
    }

    if ($Mode -eq 'Skip') {
        $result.Status = 'skipped'
        $result.Detail = 'Skipped (leaving the server copy alone)'
        return $result
    }
    if ([string]::IsNullOrWhiteSpace($ProfileName)) {
        $result.Detail = 'Could not read the Outlook profile name'
        return $result
    }

    $key = $null
    try { $key = Get-Pop3AccountKey -ProfileName $ProfileName -EmailAddress $EmailAddress } catch { $key = $null }
    if (-not $key) {
        $result.Detail = 'Could not find the account settings in the Outlook profile, and I will not invent keys'
        return $result
    }

    if ($key.Values.ContainsKey('Leave Mail On Server')) { $result.Leave = [int]$key.Values['Leave Mail On Server'] }
    if ($key.Values.ContainsKey('Remove Mail After')) { $result.RemoveDays = [int]$key.Values['Remove Mail After'] }

    $plan = Get-ServerCopyPlan -CurrentValues $key.Values -Mode $Mode -Days $Days
    $result.Missing = $plan.Missing

    if (-not $CanWrite) {
        $result.Status = 'manual'
        $result.Detail = 'Outlook was open while this ran. Editing an Outlook profile while it is running gets lost, so close Outlook and run again.'
        return $result
    }

    if ($plan.Changes.Count -gt 0) {
        $stamp = (Get-Date).ToString('yyyyMMdd-HHmmss')
        $backup = Join-WinPath -Parent $env:TEMP -Child ('outlook-profile-' + $stamp + '.reg')
        $backupOk = $false
        try {
            & reg.exe export $key.RegPath $backup /y | Out-Null
            if (Test-Path -LiteralPath $backup) { $backupOk = $true }
        }
        catch {
            $backupOk = $false
        }
        if (-not $backupOk) {
            $result.Status = 'manual'
            $result.Detail = 'Could not back up the profile, so nothing will be changed'
            return $result
        }
        $result.BackupPath = $backup

        foreach ($change in $plan.Changes) {
            try {
                Set-ItemProperty -LiteralPath $key.KeyPath -Name $change.Name -Value ([int]$change.Value) -Type DWord
            }
            catch {
                $result.Status = 'failed'
                $result.Detail = ('Failed to change ' + $change.Name + ': ' + $_.Exception.Message)
                return $result
            }
        }
    }

    $verify = $null
    try { $verify = Get-Pop3AccountKey -ProfileName $ProfileName -EmailAddress $EmailAddress } catch { $verify = $null }
    if ($verify) {
        if ($verify.Values.ContainsKey('Leave Mail On Server')) { $result.Leave = [int]$verify.Values['Leave Mail On Server'] }
        if ($verify.Values.ContainsKey('Remove Mail After')) { $result.RemoveDays = [int]$verify.Values['Remove Mail After'] }
    }

    $ok = ($null -ne $result.Leave) -and ([int]$result.Leave -eq 1)
    if ($Mode -eq 'LeaveAndRemove') {
        $ok = $ok -and ($null -ne $result.RemoveDays) -and ([int]$result.RemoveDays -eq $Days)
    }

    if ($ok) {
        if ($plan.Missing.Count -gt 0) {
            $result.Status = 'partial'
            $result.Detail = 'The existing values were fixed, the rest needs a manual step'
        }
        elseif ($plan.Changes.Count -gt 0) {
            $result.Status = 'ok'
            $result.Detail = ''
        }
        else {
            $result.Status = 'already'
            $result.Detail = 'It was already set correctly'
        }
    }
    else {
        $result.Status = 'manual'
        $result.Detail = 'Could not confirm the setting was applied by the script'
    }

    return $result
}

# ----------------------------------------------------------------------------
# Password: DPAPI encryption the way Outlook does it (never written to a file)
# ----------------------------------------------------------------------------

function Get-ProtectedPasswordBlob {
    param([string]$PlainText)
    if ([string]::IsNullOrEmpty($PlainText)) { return $null }
    Add-Type -AssemblyName System.Security
    $bytes = [System.Text.Encoding]::Unicode.GetBytes($PlainText)
    $protected = [System.Security.Cryptography.ProtectedData]::Protect(
        $bytes,
        $null,
        [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
    $blob = New-Object byte[] ($protected.Length + 1)
    $blob[0] = 2
    [Array]::Copy($protected, 0, $blob, 1, $protected.Length)
    return , $blob
}

function Set-Pop3PasswordInProfile {
    param(
        [string]$ProfileName,
        [string]$EmailAddress,
        [string]$PlainPassword
    )
    $result = [pscustomobject]@{ Status = 'failed'; Detail = '' }
    if ([string]::IsNullOrEmpty($PlainPassword)) {
        $result.Detail = 'No password'
        return $result
    }
    $key = $null
    try { $key = Get-Pop3AccountKey -ProfileName $ProfileName -EmailAddress $EmailAddress } catch { $key = $null }
    if (-not $key) {
        $result.Detail = 'Could not find the account key in the new profile'
        return $result
    }
    try {
        $blob = Get-ProtectedPasswordBlob -PlainText $PlainPassword
        if (-not $blob) {
            $result.Detail = 'Could not encrypt the password'
            return $result
        }
        Set-ItemProperty -LiteralPath $key.KeyPath -Name 'POP3 Password' -Value $blob -Type Binary
        $result.Status = 'ok'
        return $result
    }
    catch {
        $result.Detail = $_.Exception.Message
        return $result
    }
}

# ----------------------------------------------------------------------------
# Build the PRF file (with no password)
# ----------------------------------------------------------------------------

function Get-LeaveOnServerHex {
    param(
        [string]$Mode,
        [int]$Days
    )
    if ($Mode -eq 'LeaveForever') { return '0x50001' }
    $value = 0x50000 + $Days
    return ('0x' + $value.ToString('X'))
}

function New-ProfilePrfText {
    param(
        [string]$EmailAddress,
        [string]$DisplayName,
        [string]$ProfileName,
        [string]$StoreName,
        [string]$PstPath,
        [string]$PopServer,
        [string]$SmtpServer,
        [string]$PopUser,
        [int]$PopPort = 995,
        [int]$SmtpPort = 465,
        [bool]$UseSsl = $true,
        [string]$LeaveMode = 'LeaveAndRemove',
        [int]$RemoveAfterDays = 6
    )

    $ssl = 0
    if ($UseSsl) { $ssl = 1 }
    $leave = Get-LeaveOnServerHex -Mode $LeaveMode -Days $RemoveAfterDays
    if ([string]::IsNullOrWhiteSpace($DisplayName)) { $DisplayName = $EmailAddress }
    if ([string]::IsNullOrWhiteSpace($StoreName)) { $StoreName = $ProfileName }
    $useSmtp = -not [string]::IsNullOrWhiteSpace($SmtpServer)

    $lines = New-Object System.Collections.ArrayList
    $add = { param($s) [void]$lines.Add($s) }

    & $add '; PRF file - Setup-OutlookCompanyMailbox-GUI.ps1'
    & $add ('; Generated: ' + (Get-Date).ToString('yyyy-MM-dd HH:mm:ss', $Inv))
    & $add '; No password is stored in this file.'
    & $add ''
    & $add '; **************************************************************'
    & $add '; Section 1 - Profile Defaults'
    & $add '; **************************************************************'
    & $add '[General]'
    & $add 'Custom=1'
    & $add ('ProfileName=' + $ProfileName)
    & $add 'DefaultProfile=No'
    & $add 'OverwriteProfile=No'
    & $add 'ModifyDefaultProfileIfPresent=FALSE'
    & $add 'BackupProfile=No'
    & $add 'DefaultStore=Service3'
    & $add ''
    & $add '; **************************************************************'
    & $add '; Section 2 - Services in Profile'
    & $add '; **************************************************************'
    & $add '[Service List]'
    & $add 'Service1=Microsoft Outlook Client'
    & $add 'Service2=Internet Mail'
    & $add 'Service3=Unicode Personal Folders'
    & $add ''
    & $add '; **************************************************************'
    & $add '; Section 3 - List of internet accounts'
    & $add '; **************************************************************'
    & $add '[Internet Account List]'
    & $add 'Account1=I_Mail'
    & $add ''
    & $add '; **************************************************************'
    & $add '; Section 4 - Default values for each service'
    & $add '; **************************************************************'
    & $add '[Service3]'
    & $add 'UniqueService=No'
    & $add ('Name=' + $StoreName)
    & $add ('PathToPersonalFolders=' + $PstPath)
    & $add 'EncryptionType=0x80000000'
    & $add ''
    & $add '; **************************************************************'
    & $add '; Section 5 - Values for each internet account'
    & $add '; **************************************************************'
    & $add '[Account1]'
    & $add 'UniqueService=Yes'
    & $add ('AccountName=' + $EmailAddress)
    & $add ('POP3Server=' + $PopServer)
    if ($useSmtp) { & $add ('SMTPServer=' + $SmtpServer) }
    else { & $add ('SMTPServer=' + $PopServer) }
    & $add ('POP3UserName=' + $PopUser)
    & $add ('EmailAddress=' + $EmailAddress)
    & $add 'POP3UseSPA=0'
    & $add ('DisplayName=' + $DisplayName)
    & $add ('ReplyEMailAddress=' + $EmailAddress)
    if ($useSmtp) {
        & $add 'SMTPUseAuth=1'
        & $add 'SMTPAuthMethod=0'
        & $add ('SMTPUserName=' + $PopUser)
    }
    else {
        & $add 'SMTPUseAuth=0'
    }
    & $add 'ConnectionType=0'
    & $add ('LeaveOnServer=' + $leave)
    & $add 'ConnectionOID=MyConnection'
    & $add ('POP3Port=' + $PopPort)
    & $add ('POP3UseSSL=' + $ssl)
    & $add 'ServerTimeOut=60'
    if ($useSmtp) {
        & $add ('SMTPPort=' + $SmtpPort)
        & $add ('SMTPUseSSL=' + $ssl)
    }
    else {
        & $add 'SMTPPort=465'
        & $add 'SMTPUseSSL=1'
    }
    & $add ''
    & $add '; **************************************************************'
    & $add '; Section 6 - Mapping for profile properties'
    & $add '; **************************************************************'
    & $add '[Microsoft Outlook Client]'
    & $add 'SectionGUID=0a0d020000000000c000000000000046'
    & $add 'FormDirectoryPage=PT_STRING8,0x0270'
    & $add 'WebServicesLocation=PT_STRING8,0x0271'
    & $add 'ComposeWithWebServices=PT_BOOLEAN,0x0272'
    & $add 'PromptWhenUsingWebServices=PT_BOOLEAN,0x0273'
    & $add 'OpenWithWebServices=PT_BOOLEAN,0x0274'
    & $add ''
    & $add '[Unicode Personal Folders]'
    & $add 'ServiceName=MSUPST MS'
    & $add 'Name=PT_ACMECODE,0x3001'
    & $add 'PathToPersonalFolders=PT_STRING8,0x6700'
    & $add 'RememberPassword=PT_BOOLEAN,0x6701'
    & $add 'EncryptionType=PT_LONG,0x6702'
    & $add 'Password=PT_STRING8,0x6703'
    & $add ''
    & $add '; **************************************************************'
    & $add '; Section 7 - Mapping for internet account properties'
    & $add '; **************************************************************'
    & $add '[I_Mail]'
    & $add 'AccountType=POP3'
    & $add 'AccountName=PT_ACMECODE,0x0002'
    & $add 'DisplayName=PT_ACMECODE,0x000B'
    & $add 'EmailAddress=PT_ACMECODE,0x000C'
    & $add 'POP3Server=PT_ACMECODE,0x0100'
    & $add 'POP3UserName=PT_ACMECODE,0x0101'
    & $add 'POP3UseSPA=PT_LONG,0x0108'
    & $add 'Organization=PT_ACMECODE,0x0107'
    & $add 'ReplyEmailAddress=PT_ACMECODE,0x0103'
    & $add 'POP3Port=PT_LONG,0x0104'
    & $add 'POP3UseSSL=PT_LONG,0x0105'
    & $add 'SMTPServer=PT_ACMECODE,0x0200'
    & $add 'SMTPUseAuth=PT_LONG,0x0203'
    & $add 'SMTPAuthMethod=PT_LONG,0x0208'
    & $add 'SMTPUserName=PT_ACMECODE,0x0204'
    & $add 'SMTPUseSPA=PT_LONG,0x0207'
    & $add 'ConnectionType=PT_LONG,0x000F'
    & $add 'ConnectionOID=PT_ACMECODE,0x0010'
    & $add 'SMTPPort=PT_LONG,0x0201'
    & $add 'SMTPUseSSL=PT_LONG,0x0202'
    & $add 'ServerTimeOut=PT_LONG,0x0209'
    & $add 'LeaveOnServer=PT_LONG,0x1000'

    return ($lines -join "`r`n")
}

function Invoke-ProfileImport {
    param(
        [string]$PrfText,
        [string]$ProfileName,
        [string]$OutlookExe,
        [int]$TimeoutSeconds = 120
    )

    $tempName = 'outlook-profile-' + [System.Guid]::NewGuid().ToString('N') + '.prf'
    $tempPath = Join-WinPath -Parent $env:TEMP -Child $tempName

    try {
        $encoding = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($tempPath, $PrfText, $encoding)

        try {
            $acl = Get-Acl -LiteralPath $tempPath
            $acl.SetAccessRuleProtection($true, $false)
            $me = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
            $rule = New-Object System.Security.AccessControl.FileSystemAccessRule($me, 'FullControl', 'Allow')
            $acl.AddAccessRule($rule)
            Set-Acl -LiteralPath $tempPath -AclObject $acl
        }
        catch { }

        $argList = @('/importprf', ('"' + $tempPath + '"'))
        $proc = Start-Process -FilePath $OutlookExe -ArgumentList $argList -PassThru
        Write-Info ('  Outlook was started to import the profile (PID ' + $proc.Id + ')')

        $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
        $created = $false
        while ((Get-Date) -lt $deadline) {
            if (Test-OutlookProfileExists -ProfileName $ProfileName) {
                $created = $true
                break
            }
            Start-Sleep -Milliseconds 700
        }

        # Close the Outlook we started (the profile is written by now)
        Start-Sleep -Seconds 2
        foreach ($p in @(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue)) {
            try {
                if ($p.MainWindowHandle -ne 0) { [void]$p.CloseMainWindow() }
            }
            catch { }
        }
        $closeDeadline = (Get-Date).AddSeconds(20)
        while ((Get-Date) -lt $closeDeadline) {
            if (@(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue).Count -eq 0) { break }
            Start-Sleep -Milliseconds 500
        }
        foreach ($p in @(Get-Process -Name 'OUTLOOK' -ErrorAction SilentlyContinue)) {
            try { Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue } catch { }
        }

        return [pscustomobject]@{ Created = $created; PrfPath = $tempPath }
    }
    finally {
        # Overwrite the file then delete it (it holds no password anyway, just tidiness)
        try {
            if (Test-Path -LiteralPath $tempPath) {
                $len = 0
                try { $len = (Get-Item -LiteralPath $tempPath).Length } catch { $len = 0 }
                if ($len -gt 0) {
                    $junk = New-Object byte[] $len
                    (New-Object System.Random).NextBytes($junk)
                    [System.IO.File]::WriteAllBytes($tempPath, $junk)
                }
                Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
            }
        }
        catch { }
    }
}

# ----------------------------------------------------------------------------
# Mode 2: add to the current Outlook profile (same logic as the old script)
# ----------------------------------------------------------------------------

function Invoke-CurrentProfileSetup {
    param(
        [string]$Email,
        [string]$Company,
        [string]$FolderName,
        [string]$PartitionLetter,
        [bool]$MakeDefault = $true,
        [bool]$Preview = $false,
        [bool]$CopySentToPstOnImap = $true,
        [string]$ServerCopyMode = 'LeaveAndRemove',
        [int]$RemoveAfterDays = 6,

        [switch]$SkipSendTest
    )

    $script:StartedOutlook = $false
    $script:OutlookWasRunning = $false

    $mail = Get-NormalizedEmail -Value $Email
    if (-not $mail) {
        Stop-Ui ("The email '" + $Email + "' is not valid. Write it as: name@company.com")
    }

    $code = $Company
    if ([string]::IsNullOrWhiteSpace($code)) { $code = Get-DefaultCompanyCode -EmailAddress $mail }
    $code = $code.Trim().ToUpperInvariant()
    if (-not (Test-CompanyCode -Code $code)) {
        Stop-Ui ("Company code '" + $Company + "' is not valid. Use 1 to 10 English letters or digits, example: ACME")
    }

    $now = Get-Date
    $domainFolder = Get-DomainFolderName -EmailAddress $mail -Override $FolderName
    $pstBaseName = Get-PstBaseName -EmailAddress $mail -Code $code -Now $now
    $ruleName = 'CC to self - ' + $mail
    $copySentRuleName = 'Copy sent to PST - ' + $mail

    if ([string]::IsNullOrWhiteSpace($PartitionLetter)) {
        Stop-Ui 'Pick a partition from the list first.'
    }
    $outlookRoot = $PartitionLetter.TrimEnd(':').ToUpperInvariant() + ':\Outlook'

    if ($Preview) {
        $previewFolder = Join-WinPath -Parent $outlookRoot -Child $domainFolder
        Write-Section 'Preview - no changes'
        Write-Info ('  Email          : ' + $mail)
        Write-Info ('  Company code   : ' + $code)
        Write-Info ('  Domain folder  : ' + $previewFolder)
        Write-Info ('  PST file       : ' + (Join-WinPath -Parent $previewFolder -Child ($pstBaseName + '.pst')))
        Write-Info ('  CC rule        : ' + $ruleName)
        Write-Info ('  Sent rule      : ' + $(if ($CopySentToPstOnImap) { $copySentRuleName + '  (IMAP only)' } else { 'off' }))
        $previewCopy = 'not touched'
        if ($ServerCopyMode -eq 'LeaveAndRemove') { $previewCopy = 'leave a copy on the server + delete after ' + $RemoveAfterDays + ' days' }
        elseif ($ServerCopyMode -eq 'LeaveForever') { $previewCopy = 'leave a copy on the server, never delete' }
        Write-Info ('  Server copy    : ' + $previewCopy + '  (POP3)')
        Write-Info ('  Default data   : ' + $(if ($MakeDefault) { 'wanted (needs a manual step for POP3)' } else { 'not wanted' }))
        Write-Info ''
        Write-Ok 'This is a preview only - nothing was changed.'
        return
    }

    # 1) Outlook check
    Write-Section '1) Outlook check'
    $newOutlookSigns = @()
    try { $newOutlookSigns = @(Test-NewOutlookSigns) } catch { $newOutlookSigns = @() }
    if ($newOutlookSigns.Count -gt 0) {
        Write-Warn ('There are signs New Outlook is in use: ' + ($newOutlookSigns -join ' / '))
        Write-Warn 'This script works with Outlook classic only. If classic is installed too, it will carry on normally.'
    }

    $outlook = $null
    try {
        $alreadyRunning = Test-OutlookRunning
        $script:StartedOutlook = -not $alreadyRunning
        $script:OutlookWasRunning = $alreadyRunning
        $outlook = New-Object -ComObject Outlook.Application
    }
    catch {
        Stop-Ui ("Could not start Outlook classic (COM).`r`n`r`nCommon causes:`r`n  - Outlook is not installed on this machine.`r`n  - You only have New Outlook, not Outlook classic.`r`n  - COM is disabled by a security policy on this machine.`r`n`r`nNothing was changed. Install or open Outlook classic first and run again.")
    }

    $ns = $null
    try {
        $ns = Get-MapiNamespace -Outlook $outlook
    }
    catch {
        Close-OutlookIfWeStartedIt -Outlook $outlook -Namespace $null
        Stop-Ui ("Outlook opened but I could not reach the data file (MAPI profile).`r`nMake sure Outlook classic opens normally for this Windows user, then run again.")
    }

    $version = ''
    try { $version = [string]$outlook.Version } catch { $version = '' }
    $profileName = ''
    try { $profileName = [string]$ns.CurrentProfileName } catch { $profileName = '' }
    Write-Ok ('Outlook classic is running. Version: ' + $version + $(if ($profileName) { ' - Profile: ' + $profileName } else { '' }))

    if ($script:OutlookWasRunning) {
        Write-Warn 'Outlook was already open before we started. That is fine, but changing the server copy settings needs Outlook closed.'
    }

    # 2) The account
    Write-Section '2) The account in Outlook'
    $account = Get-OutlookAccount -Namespace $ns -EmailAddress $mail
    if (-not $account) {
        Close-OutlookIfWeStartedIt -Outlook $outlook -Namespace $ns
        Stop-Ui ("The email " + $mail + " is not added inside Outlook" + $(if ($profileName) { ' (profile: ' + $profileName + ')' } else { '' }) + ".`r`n`r`nThis mode does not create a new account. Use the first mode (new company profile) if you want an account with a password, or add it once from Outlook:`r`n  File > Add Account > type the email > Connect > password (or MFA approval) > Finish`r`nThen run again. Nothing on this machine was changed.`r`n`r`nNote: if this email is an alias and not the account primary address, run it with the primary address.")
    }

    $accountType = Get-AccountTypeName -Account $account
    $accountName = ''
    try { $accountName = [string]$account.DisplayName } catch { $accountName = '' }
    Write-Ok ('Account found: ' + $mail + ' - Type: ' + $accountType + $(if ($accountName) { ' - Name: ' + $accountName } else { '' }))

    # 3) Folders
    Write-Section '3) Folders'
    $domainFolderPath = Join-WinPath -Parent $outlookRoot -Child $domainFolder
    if (Test-Path -LiteralPath $domainFolderPath) {
        Write-Ok ('Folder already exists: ' + $domainFolderPath)
    }
    else {
        $null = New-Item -ItemType Directory -Path $domainFolderPath -Force
        Write-Ok ('Created folder: ' + $domainFolderPath)
    }

    # 4) The PST
    Write-Section '4) Data file (PST)'
    $pstResult = Connect-PstStore -Namespace $ns -FolderPath $domainFolderPath -BaseName $pstBaseName
    $pstPath = $pstResult.Path
    $pstStore = $pstResult.Store
    switch ($pstResult.Action) {
        'created' { Write-Ok ('Created a new PST file and added it to Outlook: ' + $pstPath) }
        'reused-file' { Write-Ok ('The file already existed; it was reused and added to Outlook: ' + $pstPath) }
        default { Write-Ok ('The file was already added to Outlook; it was reused: ' + $pstPath) }
    }
    $storeDisplay = ''
    try { $storeDisplay = [string]$pstStore.DisplayName } catch { $storeDisplay = '' }

    # 5) Delivery Location
    Write-Section '5) Default data file (Delivery Location)'
    $deliveryStatus = 'n/a'
    $deliveryNote = ''

    if ($accountType -eq 'POP3') {
        $currentDeliveryPath = ''
        try { $currentDeliveryPath = Get-StoreFilePathOrEmpty -Store $account.DeliveryStore } catch { $currentDeliveryPath = '' }

        if ($currentDeliveryPath -and (Test-SamePath -PathA $currentDeliveryPath -PathB $pstPath)) {
            $deliveryStatus = 'ok'
            Write-Ok ('The PST is the Delivery Location for the account: ' + $pstPath)
        }
        elseif (-not $MakeDefault) {
            $deliveryStatus = 'skipped'
            $deliveryNote = 'No change requested'
            Write-Info 'The PST was added as an extra store. You did not ask for it to be the default data file, so nothing is changed.'
        }
        else {
            $deliveryStatus = 'manual'
            if ($currentDeliveryPath) { Write-Warn ('Current Delivery Location: ' + $currentDeliveryPath) }
            else { Write-Warn 'Could not read the current Delivery Location from Outlook.' }
            Write-Warn 'Changing the Delivery Location of a POP3 account is not possible from Outlook COM - it needs one manual step:'
            Write-Info '         1. Outlook > File > Account Settings > Account Settings'
            Write-Info ('         2. Select ' + $mail + ' > Change Folder')
            Write-Info ('         3. Select the Inbox of "' + $storeDisplay + '" (' + $pstPath + ') > OK > Close')
            Write-Info '         4. Run again - it will confirm everything is fine'
            Add-ManualStep 'Change the POP3 Delivery Location to the PST (manual step in Outlook)'
        }
    }
    elseif ($accountType -eq 'IMAP') {
        $deliveryStatus = 'not-supported'
        $deliveryNote = 'IMAP: the OST is controlled by Outlook'
        Write-Warn 'IMAP account: the primary data file is the OST, which Outlook controls, so the PST cannot be the Delivery Location.'
        Write-Ok ('The PST was added as an extra store: ' + $pstPath)
        if ($CopySentToPstOnImap) {
            try {
                $sentFolder = $pstStore.GetDefaultFolder(5)
                $null = Set-CopySentRule -Namespace $ns -Account $account -RuleName $copySentRuleName -TargetFolder $sentFolder
                Write-Ok ('Created a rule that copies sent mail to the PST: ' + $copySentRuleName)
            }
            catch {
                Write-Warn ('Could not create the sent-items copy rule: ' + $_.Exception.Message)
                Add-Problem 'The sent-items copy rule to the PST failed'
            }
        }
        Write-Warn 'Limits: the original sent item stays in the account Sent Items (on the server). The rule copies a copy to the PST.'
    }
    elseif ($accountType -eq 'Exchange' -or $accountType -eq 'Exchange ActiveSync') {
        $deliveryStatus = 'not-supported'
        $deliveryNote = 'Exchange/M365: the PST is not the delivery store'
        Write-Warn ('Account ' + $accountType + ': the PST cannot be the Delivery Location (mail is delivered to the server mailbox/OST).')
        Write-Ok ('The PST was added as an extra archive store: ' + $pstPath)
        Write-Warn 'For automatic archiving use Outlook AutoArchive or an Archive policy from the M365 admin.'
    }
    else {
        $deliveryStatus = 'unknown'
        Write-Warn ('Account type (' + $accountType + ') is not known to this script. The PST was added as an extra store only, and the Delivery Location is untouched.')
    }

    # 6) The CC rule
    Write-Section '6) Outgoing mail rule'
    $ruleStatus = 'skipped'
    try {
        $null = Set-CcSelfRule -Namespace $ns -Account $account -RuleName $ruleName -EmailAddress $mail
        $ruleStatus = 'ok'
        Write-Ok ('Created the rule: ' + $ruleName + '  (CC: ' + $mail + ')')
        Write-Warn 'If the rule is not visible in Outlook: close Outlook and open it again (or Rules > Manage Rules).'
    }
    catch {
        $ruleStatus = 'failed'
        Write-Bad ('The CC rule failed: ' + $_.Exception.Message)
        Add-Problem ('The CC rule failed: ' + $_.Exception.Message)
    }

    # 7) Send/Receive
    if ($SkipSendTest) {
        Write-Info '  Send/Receive test skipped.'
    }
    else {
        try {
            $ns.SendAndReceive($false) | Out-Null
            Write-Info '  Send/Receive was triggered.'
        }
        catch {
            Write-Warn ('Send/Receive could not run from the script: ' + $_.Exception.Message)
        }
    }

    # 8) Server copy (POP3) - after Outlook is closed
    Write-Section '8) Copies of messages on the server (POP3)'
    $serverCopy = [pscustomobject]@{
        Status     = 'n/a'
        Detail     = ''
        BackupPath = ''
        Leave      = $null
        RemoveDays = $null
        Missing    = @()
    }

    Close-OutlookIfWeStartedIt -Outlook $outlook -Namespace $ns
    $outlook = $null
    $ns = $null

    if ($accountType -ne 'POP3') {
        Write-Info '  Not a POP3 account, this step does not apply.'
    }
    else {
        $canWrite = -not $script:OutlookWasRunning
        $serverCopy = Set-ServerCopySettings -ProfileName $profileName -EmailAddress $mail -Mode $ServerCopyMode -Days $RemoveAfterDays -CanWrite $canWrite

        if ($null -ne $serverCopy.Leave) {
            $leaveText = 'OFF'
            if ([int]$serverCopy.Leave -eq 1) { $leaveText = 'ON' }
            Write-Info ('  Leave a copy on server: ' + $leaveText)
        }
        if ($null -ne $serverCopy.RemoveDays) {
            Write-Info ('  Delete from the server after: ' + $serverCopy.RemoveDays + ' days')
        }

        switch ($serverCopy.Status) {
            'ok' { Write-Ok ('Set: leave a copy on the server ON + delete after ' + $RemoveAfterDays + ' days') }
            'already' { Write-Ok 'It was already correct, no change needed' }
            'skipped' { Write-Warn 'Skipped. Check it yourself.' }
            'partial' {
                Write-Warn $serverCopy.Detail
                Write-Warn 'Finish the rest in Outlook: Account Settings > select the account > Change > More Settings > Advanced'
            }
            default {
                Write-Warn $serverCopy.Detail
                Write-Warn 'Do it in Outlook: Account Settings > select the account > Change > More Settings > Advanced'
            }
        }
        if ($serverCopy.BackupPath) {
            Write-Info ('  Profile backup: ' + $serverCopy.BackupPath)
        }
        if ($serverCopy.Status -ne 'ok' -and $serverCopy.Status -ne 'already' -and $serverCopy.Status -ne 'skipped') {
            Add-ManualStep ('Server copy (POP3): Account Settings > select the account > Change > More Settings > Advanced > tick "Leave a copy of messages on the server" and choose "Remove from server after ' + $RemoveAfterDays + ' days"')
        }
    }

    # 9) Summary
    Write-Section 'Summary'
    $serverCopyText = 'not applicable'
    if ($accountType -eq 'POP3') {
        if ($null -ne $serverCopy.Leave) {
            $leaveText = 'OFF'
            if ([int]$serverCopy.Leave -eq 1) { $leaveText = 'ON' }
            $serverCopyText = 'Leave on server = ' + $leaveText
            if ($null -ne $serverCopy.RemoveDays) { $serverCopyText = $serverCopyText + ' / delete after ' + $serverCopy.RemoveDays + ' days' }
            $serverCopyText = $serverCopyText + '  [' + $serverCopy.Status + ']'
        }
        else {
            $serverCopyText = 'could not verify  [' + $serverCopy.Status + ']'
        }
    }

    Write-Info ('  Account        : ' + $mail + '  (' + $accountType + ')')
    Write-Info ('  Profile        : ' + $profileName)
    Write-Info ('  PST            : ' + $pstPath)
    Write-Info ('  Store name     : ' + $storeDisplay)
    Write-Info ('  CC rule        : ' + $ruleName + '  [' + $ruleStatus + ']')
    Write-Info ('  Delivery      : ' + $deliveryStatus + $(if ($deliveryNote) { '  - ' + $deliveryNote } else { '' }))
    Write-Info ('  Server copy    : ' + $serverCopyText)
}

# ----------------------------------------------------------------------------
# Mode 1: new company profile (PRF + outlook.exe /importprf)
# ----------------------------------------------------------------------------

function Invoke-NewProfileSetup {
    param(
        [string]$Email,
        [string]$Password,
        [string]$Company,
        [string]$ProfileNameOverride,
        [string]$FolderName,
        [string]$PartitionLetter,
        [string]$PopServer,
        [string]$SmtpServer,
        [int]$PopPort = 995,
        [int]$SmtpPort = 465,
        [bool]$UseSsl = $true,
        [bool]$MakeDefault = $true,
        [bool]$Preview = $false,
        [string]$ServerCopyMode = 'LeaveAndRemove',
        [int]$RemoveAfterDays = 6
    )

    $mail = Get-NormalizedEmail -Value $Email
    if (-not $mail) {
        Stop-Ui ("The email '" + $Email + "' is not valid. Write it as: name@company.com")
    }
    if ([string]::IsNullOrEmpty($Password)) {
        Stop-Ui 'Type the password. It is required in the new-profile mode so the account can work.'
    }

    $code = $Company
    if ([string]::IsNullOrWhiteSpace($code)) { $code = Get-DefaultCompanyCode -EmailAddress $mail }
    $code = $code.Trim().ToUpperInvariant()
    if (-not (Test-CompanyCode -Code $code)) {
        Stop-Ui ("Company code '" + $Company + "' is not valid. Use 1 to 10 English letters or digits, example: ACME")
    }

    if ([string]::IsNullOrWhiteSpace($PopServer)) { Stop-Ui 'Type the POP3 server (example: mail.company.com).' }
    $useSmtp = -not [string]::IsNullOrWhiteSpace($SmtpServer)

    $now = Get-Date
    $domainFolder = Get-DomainFolderName -EmailAddress $mail -Override $FolderName
    $pstBaseName = Get-PstBaseName -EmailAddress $mail -Code $code -Now $now
    $profileName = $mail
    if (-not [string]::IsNullOrWhiteSpace($ProfileNameOverride)) { $profileName = ($ProfileNameOverride.Trim() -replace '[\\/]', '') }
    if ([string]::IsNullOrWhiteSpace($profileName)) { $profileName = $mail }

    if ([string]::IsNullOrWhiteSpace($PartitionLetter)) {
        Stop-Ui 'Pick a partition from the list first.'
    }
    $outlookRoot = $PartitionLetter.TrimEnd(':').ToUpperInvariant() + ':\Outlook'
    $domainFolderPath = Join-WinPath -Parent $outlookRoot -Child $domainFolder
    $pstPath = Join-WinPath -Parent $domainFolderPath -Child ($pstBaseName + '.pst')

    if ($Preview) {
        Write-Section 'Preview - no changes'
        Write-Info ('  Email          : ' + $mail)
        Write-Info ('  New profile    : ' + $profileName)
        Write-Info ('  Domain folder  : ' + $domainFolderPath)
        Write-Info ('  PST file       : ' + $pstPath)
        Write-Info ('  POP3 server    : ' + $PopServer + '  (port ' + $PopPort + ')')
        Write-Info ('  SMTP server    : ' + $(if ($useSmtp) { $SmtpServer + '  (port ' + $SmtpPort + ')' } else { 'not used' }))
        Write-Info ('  Outgoing       : ' + $(if ($useSmtp) { 'used (' + $SmtpServer + ', port ' + $SmtpPort + ')' } else { $PopServer + ', port 465, SSL, no auth (fixed)' }))
        Write-Info ('  SSL            : ' + $(if ($UseSsl) { 'on' } else { 'off' }))
        Write-Info ('  Server copy    : ' + $(if ($ServerCopyMode -eq 'LeaveForever') { 'leave a copy on the server, never delete' } elseif ($ServerCopyMode -eq 'Skip') { 'not touched' } else { 'leave a copy + delete after ' + $RemoveAfterDays + ' days' }))
        Write-Info ('  Windows default profile: will not change')
        Write-Info ('  Current profile: not touched')
        Write-Info ''
        Write-Ok 'This is a preview only - nothing was changed.'
        return
    }

    # 1) Outlook classic
    Write-Section '1) Outlook check'
    $newOutlookSigns = @()
    try { $newOutlookSigns = @(Test-NewOutlookSigns) } catch { $newOutlookSigns = @() }
    if ($newOutlookSigns.Count -gt 0) {
        Write-Warn ('There are signs New Outlook is in use: ' + ($newOutlookSigns -join ' / '))
        Write-Warn 'This works with Outlook classic only.'
    }

    $outlookExe = Get-OutlookExePath
    if (-not $outlookExe) {
        Stop-Ui ("Could not find OUTLOOK.EXE.`r`n`r`nThis mode needs Outlook classic (Office 2016/2019/2021) installed.`r`nNew Outlook alone is not enough. Nothing was changed.")
    }
    Write-Ok ('Outlook classic found: ' + $outlookExe)

    if (Test-OutlookRunning) {
        Stop-Ui ("Outlook is open right now.`r`n`r`nTo create a new profile, Outlook has to be closed.`r`nClose Outlook (File > Exit) and press Run again.`r`nNothing was changed.")
    }
    Write-Ok 'Outlook is closed - good.'

    if (Test-OutlookProfileExists -ProfileName $profileName) {
        Stop-Ui ("An Outlook profile named '" + $profileName + "' already exists.`r`n`r`nI will not touch it and will not create another one with the same name.`r`nTo start over: Control Panel > Mail > Show Profiles > select '" + $profileName + "' > Remove, then run again.`r`nOr change the company code in the window (that becomes a different profile name).`r`nNothing was changed.")
    }
    Write-Ok ('There is already an Outlook profile named "' + $profileName + '" - we will create a new one.')

    # 2) Folder and PST
    Write-Section '2) Folder and data file'
    if (Test-Path -LiteralPath $domainFolderPath) {
        Write-Ok ('Folder already exists: ' + $domainFolderPath)
    }
    else {
        $null = New-Item -ItemType Directory -Path $domainFolderPath -Force
        Write-Ok ('Created folder: ' + $domainFolderPath)
    }
    if (Test-Path -LiteralPath $pstPath) {
        Write-Warn ('A file with the same name already exists: ' + $pstPath)
        Write-Warn 'Outlook will use it. If you do not want that, change the company code or the month.'
    }
    else {
        Write-Ok ('The PST file will be created here: ' + $pstPath)
    }

    # 3) Build and import the PRF
    Write-Section '3) Creating the new profile'
    $leaveMode = $ServerCopyMode
    if ($leaveMode -eq 'Skip') { $leaveMode = 'LeaveForever' }
    $prfText = New-ProfilePrfText -EmailAddress $mail -DisplayName $mail -ProfileName $profileName `
        -StoreName $pstBaseName -PstPath $pstPath -PopServer $PopServer -SmtpServer $SmtpServer -PopUser $mail `
        -PopPort $PopPort -SmtpPort $SmtpPort -UseSsl $UseSsl `
        -LeaveMode $leaveMode -RemoveAfterDays $RemoveAfterDays
    Write-Info ('  PRF file built in memory (with no password). Size: ' + $prfText.Length + ' characters.')

    $importResult = $null
    try {
        $importResult = Invoke-ProfileImport -PrfText $prfText -ProfileName $profileName -OutlookExe $outlookExe
    }
    catch {
        Stop-Ui ("The profile import failed: " + $_.Exception.Message + "`r`n`r`nMake sure Outlook is closed and run again. Nothing in your current profile was changed.")
    }

    if (-not $importResult.Created) {
        Write-Bad ('Could not find the profile "' + $profileName + '" after the import.')
        Write-Bad 'Outlook probably showed a message or a window. Try: open Outlook once, close it, and run again.'
        Add-Problem 'The PRF import did not create the profile'
        Stop-Ui 'The profile was not created. See the log above.'
    }
    Write-Ok ('The profile "' + $profileName + '" was created, with the account ' + $mail + ' and the PST.')

    # 4) Password
    Write-Section '4) Password in the new profile'
    Write-Warn 'Important: a PRF file cannot carry the password (Microsoft blocks that).'
    $pwdResult = Set-Pop3PasswordInProfile -ProfileName $profileName -EmailAddress $mail -PlainPassword $Password
    if ($pwdResult.Status -eq 'ok') {
        Write-Ok 'The password was written into the new profile encrypted (DPAPI) - the same way Outlook does it when you tick Remember password.'
        Write-Warn 'If Outlook asks for the password the first time: type it once and tick "Remember password". It will not ask again.'
    }
    else {
        Write-Warn ('Could not write the password automatically: ' + $pwdResult.Detail)
        Write-Warn 'The account exists and the rest of the setup is complete. The first time, Outlook will ask for the password: type it and tick "Remember password".'
        Add-ManualStep ('First run of the profile "' + $profileName + '": type the password once in the Outlook window and tick Remember password')
    }

    # 5) Summary
    Write-Section 'Summary'
    Write-Info ('  New profile      : ' + $profileName)
    Write-Info ('  Email            : ' + $mail)
    Write-Info ('  PST              : ' + $pstPath)
    Write-Info ('  Default data     : ' + $(if ($MakeDefault) { 'the PST is the Default Store of the new profile' } else { 'the PST was added as a store (Outlook picks the default)' }))
    Write-Info ('  SMTP             : ' + $(if ($useSmtp) { 'configured (' + $SmtpServer + ')' } else { 'not used (incoming server, port 465, SSL, no auth)' }))
    Write-Info ('  Current profile  : nothing changed')
    Write-Info ('  Windows default profile: left as it is')
    Write-Info ''
    Write-Info '  How to open the new profile:'
    Write-Info ('   "' + $outlookExe + '" /profile "' + $profileName + '"')
    Write-Info '   Or create a desktop shortcut with that target and name it e.g. "' + $profileName + '".'
    Write-Info '   Or Control Panel > Mail > Show Profiles > select the profile > Always use this profile (if you want it as the default).'
}

# ----------------------------------------------------------------------------
# The window
# ----------------------------------------------------------------------------

function Show-MainWindow {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $script:Drives = @()
    $script:AutoCode = ''
    $script:AutoFolder = ''
    $script:AutoPop = ''
    $script:AutoSmtp = ''
    $script:LogBox = $null
    $script:Closing = $false

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Setup Outlook Company Mailbox'
    $form.ClientSize = New-Object System.Drawing.Size(760, 762)
    $form.MinimumSize = New-Object System.Drawing.Size(720, 620)
    $form.StartPosition = 'CenterScreen'
    $form.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $form.RightToLeft = [System.Windows.Forms.RightToLeft]::Yes
    $form.RightToLeftLayout = $true
    $form.MaximizeBox = $false

    $title = New-Object System.Windows.Forms.Label
    $title.Text = 'Setup Outlook Company Mailbox'
    $title.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
    $title.SetBounds(16, 12, 720, 30)
    $form.Controls.Add($title)

    $subtitle = New-Object System.Windows.Forms.Label
    $subtitle.Text = 'Fill in the details and press "Run". The password stays in memory only and is never written to any file or log.'
    $subtitle.ForeColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
    $subtitle.SetBounds(16, 44, 720, 20)
    $form.Controls.Add($subtitle)

    # --- Account details
    $grpAccount = New-Object System.Windows.Forms.GroupBox
    $grpAccount.Text = 'Account details'
    $grpAccount.SetBounds(16, 72, 728, 190)
    $form.Controls.Add($grpAccount)

    $lblEmail = New-Object System.Windows.Forms.Label
    $lblEmail.Text = 'Email address'
    $lblEmail.SetBounds(14, 30, 130, 20)
    $grpAccount.Controls.Add($lblEmail)

    $txtEmail = New-Object System.Windows.Forms.TextBox
    $txtEmail.SetBounds(150, 26, 320, 24)
    $txtEmail.Text = ''
    $grpAccount.Controls.Add($txtEmail)

    $lblPassword = New-Object System.Windows.Forms.Label
    $lblPassword.Text = 'Password'
    $lblPassword.SetBounds(14, 62, 130, 20)
    $grpAccount.Controls.Add($lblPassword)

    $txtPassword = New-Object System.Windows.Forms.TextBox
    $txtPassword.SetBounds(150, 58, 320, 24)
    $txtPassword.UseSystemPasswordChar = $true
    $grpAccount.Controls.Add($txtPassword)

    $lblPasswordNote = New-Object System.Windows.Forms.Label
    $lblPasswordNote.Text = 'This mode does not use the password. The account must already be added from Outlook: File > Add Account.'
    $lblPasswordNote.ForeColor = [System.Drawing.Color]::FromArgb(150, 80, 0)
    $lblPasswordNote.SetBounds(480, 54, 240, 64)
    $lblPasswordNote.Visible = $false
    $grpAccount.Controls.Add($lblPasswordNote)

    $lblCompany = New-Object System.Windows.Forms.Label
    $lblCompany.Text = 'Company code'
    $lblCompany.SetBounds(14, 94, 130, 20)
    $grpAccount.Controls.Add($lblCompany)

    $txtCompany = New-Object System.Windows.Forms.TextBox
    $txtCompany.SetBounds(150, 90, 120, 24)
    $txtCompany.CharacterCasing = 'Upper'
    $grpAccount.Controls.Add($txtCompany)

    $lblCompanyHint = New-Object System.Windows.Forms.Label
    $lblCompanyHint.Text = '(default: first 3 letters of the domain)'
    $lblCompanyHint.ForeColor = [System.Drawing.Color]::FromArgb(120, 120, 120)
    $lblCompanyHint.SetBounds(280, 94, 200, 20)
    $grpAccount.Controls.Add($lblCompanyHint)

    $lblFolder = New-Object System.Windows.Forms.Label
    $lblFolder.Text = 'Domain folder name'
    $lblFolder.SetBounds(14, 126, 130, 20)
    $grpAccount.Controls.Add($lblFolder)

    $txtFolder = New-Object System.Windows.Forms.TextBox
    $txtFolder.SetBounds(150, 122, 320, 24)
    $grpAccount.Controls.Add($txtFolder)

    $lblProfileName = New-Object System.Windows.Forms.Label
    $lblProfileName.Text = 'Profile name (optional)'
    $lblProfileName.SetBounds(480, 126, 240, 18)
    $grpAccount.Controls.Add($lblProfileName)

    $txtProfileName = New-Object System.Windows.Forms.TextBox
    $txtProfileName.SetBounds(480, 146, 240, 24)
    $grpAccount.Controls.Add($txtProfileName)

    $lblPeriodCaption = New-Object System.Windows.Forms.Label
    $lblPeriodCaption.Text = 'Month and year'
    $lblPeriodCaption.SetBounds(14, 158, 130, 20)
    $grpAccount.Controls.Add($lblPeriodCaption)

    $lblPeriod = New-Object System.Windows.Forms.Label
    $lblPeriod.SetBounds(150, 158, 320, 20)
    $lblPeriod.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $grpAccount.Controls.Add($lblPeriod)

    # --- Server settings
    $grpServer = New-Object System.Windows.Forms.GroupBox
    $grpServer.Text = 'Mail servers (new profile only)'
    $grpServer.SetBounds(16, 270, 728, 92)
    $form.Controls.Add($grpServer)

    $lblPop = New-Object System.Windows.Forms.Label
    $lblPop.Text = 'POP3 server'
    $lblPop.SetBounds(14, 28, 100, 20)
    $grpServer.Controls.Add($lblPop)

    $txtPop = New-Object System.Windows.Forms.TextBox
    $txtPop.SetBounds(120, 24, 220, 24)
    $grpServer.Controls.Add($txtPop)

    $lblPopPort = New-Object System.Windows.Forms.Label
    $lblPopPort.Text = 'port'
    $lblPopPort.SetBounds(350, 28, 40, 20)
    $grpServer.Controls.Add($lblPopPort)

    $txtPopPort = New-Object System.Windows.Forms.TextBox
    $txtPopPort.SetBounds(392, 24, 60, 24)
    $txtPopPort.Text = '995'
    $grpServer.Controls.Add($txtPopPort)

    $lblSmtp = New-Object System.Windows.Forms.Label
    $lblSmtp.Text = 'SMTP server'
    $lblSmtp.SetBounds(210, 58, 85, 20)
    $grpServer.Controls.Add($lblSmtp)

    $txtSmtp = New-Object System.Windows.Forms.TextBox
    $txtSmtp.SetBounds(300, 54, 150, 24)
    $grpServer.Controls.Add($txtSmtp)

    $lblSmtpPort = New-Object System.Windows.Forms.Label
    $lblSmtpPort.Text = 'port'
    $lblSmtpPort.SetBounds(455, 58, 35, 20)
    $grpServer.Controls.Add($lblSmtpPort)

    $txtSmtpPort = New-Object System.Windows.Forms.TextBox
    $txtSmtpPort.SetBounds(492, 54, 60, 24)
    $txtSmtpPort.Text = '465'
    $grpServer.Controls.Add($txtSmtpPort)

    $chkSsl = New-Object System.Windows.Forms.CheckBox
    $chkSsl.Text = 'SSL / TLS'
    $chkSsl.SetBounds(480, 24, 120, 22)
    $chkSsl.Checked = $true
    $grpServer.Controls.Add($chkSsl)

    $chkUseSmtp = New-Object System.Windows.Forms.CheckBox
    $chkUseSmtp.Text = 'Use SMTP for sending'
    $chkUseSmtp.SetBounds(14, 56, 190, 22)
    $chkUseSmtp.Checked = $false
    $grpServer.Controls.Add($chkUseSmtp)

    # --- File location
    $grpPlace = New-Object System.Windows.Forms.GroupBox
    $grpPlace.Text = 'Data file location'
    $grpPlace.SetBounds(16, 368, 728, 70)
    $form.Controls.Add($grpPlace)

    $lblDrive = New-Object System.Windows.Forms.Label
    $lblDrive.Text = 'Partition'
    $lblDrive.SetBounds(14, 30, 90, 20)
    $grpPlace.Controls.Add($lblDrive)

    $cboDrive = New-Object System.Windows.Forms.ComboBox
    $cboDrive.SetBounds(110, 26, 330, 24)
    $cboDrive.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $grpPlace.Controls.Add($cboDrive)

    $chkDefault = New-Object System.Windows.Forms.CheckBox
    $chkDefault.Text = 'Make it the default data file'
    $chkDefault.SetBounds(460, 26, 250, 22)
    $chkDefault.Checked = $true
    $grpPlace.Controls.Add($chkDefault)

    # --- Mode
    $grpMode = New-Object System.Windows.Forms.GroupBox
    $grpMode.Text = 'Mode'
    $grpMode.SetBounds(16, 444, 728, 86)
    $form.Controls.Add($grpMode)

    $rdoNewProfile = New-Object System.Windows.Forms.RadioButton
    $rdoNewProfile.Text = 'New company profile (with password - fully automatic)'
    $rdoNewProfile.SetBounds(14, 24, 400, 22)
    $rdoNewProfile.Checked = $true
    $grpMode.Controls.Add($rdoNewProfile)

    $rdoCurrent = New-Object System.Windows.Forms.RadioButton
    $rdoCurrent.Text = 'Add to the current Outlook profile (PST and rule)'
    $rdoCurrent.SetBounds(14, 52, 400, 22)
    $grpMode.Controls.Add($rdoCurrent)

    $chkPreview = New-Object System.Windows.Forms.CheckBox
    $chkPreview.Text = 'Preview only (no changes)'
    $chkPreview.SetBounds(460, 24, 250, 22)
    $grpMode.Controls.Add($chkPreview)

    # --- Status and progress
    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.Text = 'Ready.'
    $lblStatus.SetBounds(16, 540, 420, 20)
    $form.Controls.Add($lblStatus)

    $pb = New-Object System.Windows.Forms.ProgressBar
    $pb.SetBounds(444, 540, 300, 18)
    $pb.Style = [System.Windows.Forms.ProgressBarStyle]::Marquee
    $pb.MarqueeAnimationSpeed = 0
    $form.Controls.Add($pb)

    $btnRun = New-Object System.Windows.Forms.Button
    $btnRun.Text = 'Run'
    $btnRun.SetBounds(16, 566, 160, 38)
    $btnRun.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $form.Controls.Add($btnRun)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = 'Close'
    $btnClose.SetBounds(186, 566, 110, 38)
    $form.Controls.Add($btnClose)

    $lblLog = New-Object System.Windows.Forms.Label
    $lblLog.Text = 'Log'
    $lblLog.SetBounds(16, 610, 100, 20)
    $form.Controls.Add($lblLog)

    $logBox = New-Object System.Windows.Forms.RichTextBox
    $logBox.SetBounds(16, 632, 728, 114)
    $logBox.ReadOnly = $true
    $logBox.BackColor = [System.Drawing.Color]::White
    $logBox.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $logBox.Anchor = 'Top,Bottom,Left,Right'
    $logBox.WordWrap = $true
    $logBox.HideSelection = $false
    $form.Controls.Add($logBox)
    $script:LogBox = $logBox

    # --- Window helpers
    $appendLog = {
        param([string]$Text, [string]$Level)
        if (-not $script:LogBox) { return }
        if ($script:LogBox.IsDisposed) { return }
        $color = [System.Drawing.Color]::FromArgb(30, 30, 30)
        $prefix = ''
        switch ($Level) {
            'ok' { $color = [System.Drawing.Color]::FromArgb(0, 110, 0); $prefix = '[OK]   ' }
            'warn' { $color = [System.Drawing.Color]::FromArgb(170, 90, 0); $prefix = '[!]    ' }
            'bad' { $color = [System.Drawing.Color]::FromArgb(170, 0, 0); $prefix = '[X]    ' }
            'section' { $color = [System.Drawing.Color]::FromArgb(0, 60, 150); $prefix = '' }
        }
        try {
            $script:LogBox.SelectionStart = $script:LogBox.TextLength
            $script:LogBox.SelectionLength = 0
            $script:LogBox.SelectionColor = $color
            $script:LogBox.AppendText($prefix + $Text + [Environment]::NewLine)
            $script:LogBox.SelectionStart = $script:LogBox.TextLength
            $script:LogBox.ScrollToCaret()
        }
        catch { }
        if (-not $script:Closing) {
            try { [System.Windows.Forms.Application]::DoEvents() } catch { }
        }
    }
    $script:LogSink = $appendLog

    $setBusy = {
        param([bool]$Busy)
        $script:Busy = $Busy
        $btnRun.Enabled = -not $Busy
        $btnClose.Enabled = -not $Busy
        foreach ($ctl in @($txtEmail, $txtPassword, $txtCompany, $txtFolder, $txtProfileName, $txtPop, $txtPopPort, $txtSmtp, $txtSmtpPort, $cboDrive, $chkSsl, $chkUseSmtp, $chkDefault, $chkPreview, $rdoNewProfile, $rdoCurrent)) {
            $ctl.Enabled = -not $Busy
        }
        if ($Busy) {
            $pb.MarqueeAnimationSpeed = 30
            $lblStatus.Text = 'Working...'
            $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        }
        else {
            $pb.MarqueeAnimationSpeed = 0
            $form.Cursor = [System.Windows.Forms.Cursors]::Default
        }
        & $refreshSmtp
        try { [System.Windows.Forms.Application]::DoEvents() } catch { }
    }

    $refreshModes = {
        $isNew = $rdoNewProfile.Checked
        $txtPassword.Enabled = $isNew -and (-not $script:Busy)
        $lblPasswordNote.Visible = -not $isNew
        $grpServer.Enabled = $isNew -and (-not $script:Busy)
        if (-not $isNew) { $txtPassword.Text = '' }
        & $refreshSmtp
    }

    $refreshSmtp = {
        $useSmtp = $chkUseSmtp.Checked
        foreach ($ctl in @($lblSmtp, $txtSmtp, $lblSmtpPort, $txtSmtpPort)) { $ctl.Visible = $useSmtp }
        $txtSmtp.Enabled = $useSmtp -and (-not $script:Busy) -and $grpServer.Enabled
        $txtSmtpPort.Enabled = $txtSmtp.Enabled
    }

    $refreshDriveList = {
        $script:Drives = @(Get-LocalDrives)
        $cboDrive.Items.Clear()
        foreach ($d in $script:Drives) {
            [void]$cboDrive.Items.Add((Format-DriveLabel -Letter $d.Letter -FreeBytes $d.FreeBytes))
        }
        if ($cboDrive.Items.Count -gt 0) {
            $idx = Select-DefaultDriveIndex -Drives $script:Drives
            if ($idx -lt 0) { $idx = 0 }
            $cboDrive.SelectedIndex = $idx
        }
    }

    $applyDefaults = {
        $email = Get-NormalizedEmail -Value $txtEmail.Text
        $domain = ''
        if ($email) { $domain = Get-EmailDomain -EmailAddress $email }
        elseif ($txtEmail.Text -match '@') { $domain = (($txtEmail.Text.Trim().ToLowerInvariant()) -split '@')[1] }

        $code = ''
        if ($domain) { $code = Get-DefaultCompanyCode -EmailAddress ('x@' + $domain) }
        if ($txtCompany.Text -eq '' -or $txtCompany.Text -eq $script:AutoCode) {
            $txtCompany.Text = $code
            $script:AutoCode = $code
        }

        $folder = $domain
        if ($txtFolder.Text -eq '' -or $txtFolder.Text -eq $script:AutoFolder) {
            $txtFolder.Text = $folder
            $script:AutoFolder = $folder
        }

        if ($domain) {
            $pop = 'mail.' + $domain
            $smtp = 'smtp.' + $domain
            if ($txtPop.Text -eq '' -or $txtPop.Text -eq $script:AutoPop) {
                $txtPop.Text = $pop
                $script:AutoPop = $pop
            }
            if ($txtSmtp.Text -eq '' -or $txtSmtp.Text -eq $script:AutoSmtp) {
                $txtSmtp.Text = $smtp
                $script:AutoSmtp = $smtp
            }
        }
    }

    # --- Events
    $txtEmail.Add_TextChanged({ & $applyDefaults })
    $rdoNewProfile.Add_CheckedChanged({ & $refreshModes })
    $chkUseSmtp.Add_CheckedChanged({ & $refreshSmtp })
    $rdoCurrent.Add_CheckedChanged({ & $refreshModes })

    $btnClose.Add_Click({
            if ($script:Busy) { return }
            $form.Close()
        })

    $form.Add_FormClosing({
            param($sender, $e)
            if ($script:Busy) {
                $e.Cancel = $true
                return
            }
            $script:Closing = $true
        })

    $btnRun.Add_Click({
            if ($script:Busy) { return }

            $script:Problems.Clear()
            $script:ManualSteps.Clear()
            $logBox.Clear()

            $email = $txtEmail.Text.Trim()
            $isNew = $rdoNewProfile.Checked
            $useSmtp = $isNew -and $chkUseSmtp.Checked

            if (-not (Get-NormalizedEmail -Value $email)) {
                [void][System.Windows.Forms.MessageBox]::Show('Type a valid email in the form: name@company.com', 'Notice', 'OK', 'Warning')
                return
            }
            if (-not (Test-CompanyCode -Code $txtCompany.Text)) {
                [void][System.Windows.Forms.MessageBox]::Show('The company code must be 1 to 10 English letters or digits (example: ACME).', 'Notice', 'OK', 'Warning')
                return
            }
            if ([string]::IsNullOrWhiteSpace($txtFolder.Text)) {
                [void][System.Windows.Forms.MessageBox]::Show('Type the domain folder name.', 'Notice', 'OK', 'Warning')
                return
            }
            if ($cboDrive.SelectedIndex -lt 0) {
                [void][System.Windows.Forms.MessageBox]::Show('No partition in the list. Make sure a local drive is available.', 'Notice', 'OK', 'Warning')
                return
            }
            if ($isNew -and $txtPassword.Text.Length -eq 0) {
                [void][System.Windows.Forms.MessageBox]::Show('Type the password (required in the new-profile mode).', 'Notice', 'OK', 'Warning')
                return
            }
            if ($isNew -and [string]::IsNullOrWhiteSpace($txtPop.Text)) {
                [void][System.Windows.Forms.MessageBox]::Show('Type the POP3 server.', 'Notice', 'OK', 'Warning')
                return
            }
            if ($useSmtp -and [string]::IsNullOrWhiteSpace($txtSmtp.Text)) {
                [void][System.Windows.Forms.MessageBox]::Show('Type the SMTP server.', 'Notice', 'OK', 'Warning')
                return
            }

            $popPort = 110
            $smtpPort = 25
            if ($isNew) {
                if (-not [int]::TryParse($txtPopPort.Text.Trim(), [ref]$popPort) -or $popPort -lt 1 -or $popPort -gt 65535) {
                    [void][System.Windows.Forms.MessageBox]::Show('POP3 port is not valid (1-65535).', 'Notice', 'OK', 'Warning')
                    return
                }
                if ($useSmtp -and (-not [int]::TryParse($txtSmtpPort.Text.Trim(), [ref]$smtpPort) -or $smtpPort -lt 1 -or $smtpPort -gt 65535)) {
                    [void][System.Windows.Forms.MessageBox]::Show('SMTP port is not valid (1-65535).', 'Notice', 'OK', 'Warning')
                    return
                }
            }

            $letter = $script:Drives[$cboDrive.SelectedIndex].Letter
            $password = $txtPassword.Text

            & $setBusy $true
            $result = 'ok'
            try {
                if ($isNew) {
                    Write-Section 'New company profile'
                    Invoke-NewProfileSetup -Email $email -Password $password -Company $txtCompany.Text -ProfileNameOverride $txtProfileName.Text -FolderName $txtFolder.Text `
                        -PartitionLetter $letter -PopServer $txtPop.Text.Trim() -SmtpServer $(if ($useSmtp) { $txtSmtp.Text.Trim() } else { '' }) `
                        -PopPort $popPort -SmtpPort $smtpPort -UseSsl $chkSsl.Checked `
                        -MakeDefault $chkDefault.Checked -Preview $chkPreview.Checked -ServerCopyMode 'LeaveAndRemove' -RemoveAfterDays 6
                }
                else {
                    Write-Section 'Add to the current profile'
                    Invoke-CurrentProfileSetup -Email $email -Company $txtCompany.Text -FolderName $txtFolder.Text `
                        -PartitionLetter $letter -MakeDefault $chkDefault.Checked -Preview $chkPreview.Checked `
                        -CopySentToPstOnImap $true -ServerCopyMode 'LeaveAndRemove' -RemoveAfterDays 6 -SkipSendTest
                }
            }
            catch {
                $ex = $_.Exception
                $isStop = $false
                try { $isStop = [bool]$ex.Data['UiStop'] } catch { $isStop = $false }
                if ($isStop) {
                    Write-Ui ''
                    Write-Bad $ex.Message
                }
                else {
                    Write-Ui ''
                    Write-Bad ('Unexpected error: ' + $ex.Message)
                    if ($ex.InnerException) { Write-Bad ('  Details: ' + $ex.InnerException.Message) }
                }
                $result = 'failed'
            }
            finally {
                $password = $null
                $txtPassword.Text = ''
                & $setBusy $false
                & $refreshModes
            }

            Write-Ui ''
            if ($script:ManualSteps.Count -gt 0) {
                Write-Ui 'Manual steps needed:' 'warn'
                foreach ($step in $script:ManualSteps) { Write-Ui ('  - ' + $step) 'warn' }
            }
            if ($script:Problems.Count -gt 0) {
                Write-Ui 'Things that failed:' 'bad'
                foreach ($problem in $script:Problems) { Write-Ui ('  - ' + $problem) 'bad' }
            }

            if ($result -eq 'failed' -or $script:Problems.Count -gt 0) {
                $lblStatus.Text = 'Finished - there are problems (see the log).'
                Write-Bad 'Result: partly done or failed - see the log above.'
            }
            elseif ($script:ManualSteps.Count -gt 0) {
                $lblStatus.Text = 'Finished - manual steps remain (see the log).'
                Write-Warn 'Result: everything was done except the manual steps listed.'
            }
            else {
                $lblStatus.Text = 'Finished successfully.'
                Write-Ok 'Result: all good.'
            }
        })

    # --- Start up
    $now = Get-Date
    $lblPeriod.Text = $now.ToString('MM-yyyy', $Inv) + '  (' + $now.ToString('MMMM yyyy', (New-Object System.Globalization.CultureInfo('ar-EG'))) + ')'
    & $refreshDriveList
    & $refreshModes
    & $refreshSmtp
    & $applyDefaults

    Write-Info 'Ready. Type the email first, the rest fills itself in.'
    if ($script:Drives.Count -eq 0) {
        Write-Warn 'No local drives detected. Make sure a partition is available on this machine.'
    }

    [void]$form.ShowDialog()
    $script:LogSink = $null
}

# ----------------------------------------------------------------------------
# Self-test (no window) - checks the logic
# ----------------------------------------------------------------------------

function Invoke-SelfTest {
    $script:Failures = 0
    $script:Checks = 0

    function Test-That {
        param(
            [string]$Name,
            $Actual,
            $Expected
        )
        $script:Checks++
        $a = [string]$Actual
        $e = [string]$Expected
        if ($a -ceq $e) {
            Write-Host ('  PASS  ' + $Name) -ForegroundColor Green
        }
        else {
            $script:Failures++
            Write-Host ('  FAIL  ' + $Name + '  (expected: ' + $e + ' / got: ' + $a + ')') -ForegroundColor Red
        }
    }

    Write-Host '== Logic self-test ==' -ForegroundColor Cyan

    Test-That 'valid email' (Get-NormalizedEmail -Value ' J.Doe@Contoso.com ') 'j.doe@contoso.com'
    Test-That 'bad email (no @)' (Get-NormalizedEmail -Value 'bad') ''
    Test-That 'bad email (no domain)' (Get-NormalizedEmail -Value 'a@b') ''
    Test-That 'empty email' (Get-NormalizedEmail -Value '  ') ''

    Test-That 'company code: contoso.com' (Get-DefaultCompanyCode -EmailAddress 'j.doe@contoso.com') 'CON'
    Test-That 'company code: fabrikam.com' (Get-DefaultCompanyCode -EmailAddress 'a.smith@fabrikam.com') 'FAB'
    Test-That 'company code: northwind.com' (Get-DefaultCompanyCode -EmailAddress 'j.doe@northwind.com') 'NOR'
    Test-That 'company code: short domain' (Get-DefaultCompanyCode -EmailAddress 'x@ab.co') 'AB'
    Test-That 'valid code ACME' (Test-CompanyCode -Code 'ACME') 'True'
    Test-That 'bad code (symbols)' (Test-CompanyCode -Code 'U-NI') 'False'
    Test-That 'bad code (too long)' (Test-CompanyCode -Code 'ABCDEFGHIJK') 'False'

    $fixed = Get-Date '2026-03-05 10:00:00'
    Test-That 'PST name' (Get-PstBaseName -EmailAddress 'j.doe@contoso.com' -Code 'ACME' -Now $fixed) 'j ACME 03-2026'
    Test-That 'PST name (other domain)' (Get-PstBaseName -EmailAddress 'a.smith@fabrikam.com' -Code 'FAB' -Now $fixed) 'a FAB 03-2026'

    Test-That 'domain folder (default)' (Get-DomainFolderName -EmailAddress 'j.doe@contoso.com' -Override '') 'contoso.com'
    Test-That 'domain folder (custom)' (Get-DomainFolderName -EmailAddress 'a@b.com' -Override ' contoso mail ') 'contoso mail'
    Test-That 'domain folder (blocked characters)' (Get-DomainFolderName -EmailAddress 'a@b.com' -Override 'ab:cd*e?f') 'abcdef'

    Test-That 'path' (Join-WinPath -Parent 'D:\Outlook\' -Child '\contoso.com') 'D:\Outlook\contoso.com'
    Test-That 'path 2' (Join-WinPath -Parent 'D:\Outlook' -Child 'x.pst') 'D:\Outlook\x.pst'

    Test-That 'drive label' (Format-DriveLabel -Letter 'D' -FreeBytes (120GB)) 'D: — 120 GB free'
    Test-That 'drive label (small)' (Format-DriveLabel -Letter 'C' -FreeBytes (3.46GB)) 'C: — 3.5 GB free'

    $drivesA = @(
        [pscustomobject]@{ Letter = 'C'; FreeBytes = (1GB) },
        [pscustomobject]@{ Letter = 'D'; FreeBytes = (50GB) }
    )
    Test-That 'pick first drive with 2GB+' (Select-DefaultDriveIndex -Drives $drivesA) '1'
    $drivesB = @([pscustomobject]@{ Letter = 'C'; FreeBytes = (1GB) })
    Test-That 'no drive with 2GB - picks the first' (Select-DefaultDriveIndex -Drives $drivesB) '0'
    Test-That 'no drives' (Select-DefaultDriveIndex -Drives @()) '-1'

    Test-That 'LeaveForever' (Get-LeaveOnServerHex -Mode 'LeaveForever' -Days 6) '0x50001'
    Test-That 'LeaveAndRemove 6' (Get-LeaveOnServerHex -Mode 'LeaveAndRemove' -Days 6) '0x50006'
    Test-That 'LeaveAndRemove 5' (Get-LeaveOnServerHex -Mode 'LeaveAndRemove' -Days 5) '0x50005'

    $planNew = Get-ServerCopyPlan -CurrentValues @{ 'Leave Mail On Server' = 0 } -Mode 'LeaveAndRemove' -Days 6
    Test-That 'server copy plan: one change' ($planNew.Changes.Count) '1'
    Test-That 'server copy plan: missing keys' (($planNew.Missing -join ',')) 'Remove Mail After'
    $planOk = Get-ServerCopyPlan -CurrentValues @{ 'Leave Mail On Server' = 1; 'Remove Mail' = 1; 'Remove Mail After' = 6 } -Mode 'LeaveAndRemove' -Days 6
    Test-That 'server copy plan: already correct' ($planOk.Changes.Count) '0'
    $planSkip = Get-ServerCopyPlan -CurrentValues @{} -Mode 'Skip' -Days 6
    Test-That 'server copy plan: skipped' ($planSkip.Skip) 'True'

    $prf = New-ProfilePrfText -EmailAddress 'j.doe@contoso.com' -DisplayName 'Jane Doe' `
        -ProfileName 'ACME' -StoreName 'j CON 12-2026' -PstPath 'D:\Outlook\contoso.com\j CON 12-2026.pst' `
        -PopServer 'mail.contoso.com' -SmtpServer 'smtp.contoso.com' -PopUser 'j.doe@contoso.com' `
        -PopPort 995 -SmtpPort 465 -UseSsl $true -LeaveMode 'LeaveAndRemove' -RemoveAfterDays 6

    Test-That 'PRF: profile name' ($prf.Contains('ProfileName=ACME')) 'True'
    Test-That 'PRF: not default' ($prf.Contains('DefaultProfile=No')) 'True'
    Test-That 'PRF: does not touch the default' ($prf.Contains('ModifyDefaultProfileIfPresent=FALSE')) 'True'
    Test-That 'PRF: store name' ($prf.Contains('Name=j CON 12-2026')) 'True'
    Test-That 'PRF: PST path' ($prf.Contains('PathToPersonalFolders=D:\Outlook\contoso.com\j CON 12-2026.pst')) 'True'
    Test-That 'PRF: PST is the DefaultStore' ($prf.Contains('DefaultStore=Service3')) 'True'
    Test-That 'PRF: I_Mail account' ($prf.Contains('Account1=I_Mail')) 'True'
    Test-That 'PRF: POP3 server' ($prf.Contains('POP3Server=mail.contoso.com')) 'True'
    Test-That 'PRF: SMTP server' ($prf.Contains('SMTPServer=smtp.contoso.com')) 'True'
    Test-That 'PRF: no password' ($prf.Contains('POP3Password')) 'False'
    Test-That 'PRF: no password value' ($prf -match '(?m)^\s*Password=(?!PT_)') 'False'
    Test-That 'PRF: LeaveOnServer' ($prf.Contains('LeaveOnServer=0x50006')) 'True'
    Test-That 'PRF: PST mapping' ($prf.Contains('ServiceName=MSUPST MS')) 'True'

    $prfSsl = New-ProfilePrfText -EmailAddress 'a@b.com' -DisplayName 'a@b.com' -ProfileName 'B' -PstPath 'C:\x\a.pst' `
        -PopServer 'pop.b.com' -SmtpServer 'smtp.b.com' -PopUser 'a@b.com' -PopPort 995 -SmtpPort 465 -UseSsl $true
    Test-That 'PRF: SSL on' ($prfSsl.Contains('POP3UseSSL=1')) 'True'
    Test-That 'PRF: SMTP port' ($prfSsl.Contains('SMTPPort=465')) 'True'

    $prfNoSmtp = New-ProfilePrfText -EmailAddress 'a@b.com' -DisplayName 'a@b.com' -ProfileName 'B' -PstPath 'C:\x\a.pst' `
        -PopServer 'pop.b.com' -SmtpServer '' -PopUser 'a@b.com'
    Test-That 'PRF: SMTP off uses incoming server' ($prfNoSmtp.Contains('SMTPServer=pop.b.com')) 'True'
    Test-That 'PRF: SMTP off port 465' ($prfNoSmtp.Contains('SMTPPort=465')) 'True'
    Test-That 'PRF: SMTP off SSL on' ($prfNoSmtp.Contains('SMTPUseSSL=1')) 'True'
    Test-That 'PRF: SMTP off no auth' ($prfNoSmtp -match '(?m)^SMTPUseAuth=1') 'False'
    Test-That 'PRF: SMTP off no SMTP user' ($prfNoSmtp -match '(?m)^SMTPUserName=(?!PT_)') 'False'
    Test-That 'PRF: POP3 kept without SMTP' ($prfNoSmtp.Contains('POP3Server=pop.b.com')) 'True'
    Test-That 'PRF: default POP3 port 995' ($prfNoSmtp.Contains('POP3Port=995')) 'True'
    Test-That 'PRF: default SSL on' ($prfNoSmtp.Contains('POP3UseSSL=1')) 'True'

    Write-Host ''
    if ($script:Failures -eq 0) {
        Write-Host ('All good: ' + $script:Checks + ' checks passed.') -ForegroundColor Green
        return 0
    }
    Write-Host ('There are ' + $script:Failures + ' failed checks out of ' + $script:Checks + '.') -ForegroundColor Red
    return 1
}

# ----------------------------------------------------------------------------
# Entry point
# ----------------------------------------------------------------------------

if ($SelfTest) {
    $code = Invoke-SelfTest
    exit $code
}

try {
    Show-MainWindow
}
catch {
    $msg = 'The window failed to start:' + [Environment]::NewLine + $_.Exception.Message
    try {
        Add-Type -AssemblyName System.Windows.Forms
        [void][System.Windows.Forms.MessageBox]::Show($msg, 'Error', 'OK', 'Error')
    }
    catch {
        Write-Host $msg
    }
}
