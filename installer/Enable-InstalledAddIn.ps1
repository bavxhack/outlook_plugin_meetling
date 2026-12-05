# MSI transaction action. Runs as the installing user, never elevated.
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][ValidateSet('x86', 'x64')][string] $Architecture,
    [Parameter(Mandatory = $true)][ValidateSet('Apply', 'Rollback', 'Commit')][string] $Mode,
    [Parameter(Mandatory = $true)][string] $BackupPath
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0
$view = if ($Architecture -eq 'x86') { [Microsoft.Win32.RegistryView]::Registry32 } else { [Microsoft.Win32.RegistryView]::Registry64 }
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
$progId = 'Meetling.OutlookAddIn'

function Test-MeetlingDisabledItem([byte[]] $Bytes) {
    # Outlook's records contain NUL-terminated UTF-16 names/paths after a binary
    # header. Match whole names only; mscoree.dll alone belongs to many add-ins.
    if ($Bytes.Length -lt 2 -or $Bytes.Length % 2 -ne 0) { return $false }
    foreach ($text in [Text.Encoding]::Unicode.GetString($Bytes).Split([char]0)) {
        if ($text -ieq $progId -or $text -ieq 'Meetling-Konferenzen' -or
            $text -ieq 'Meetling Outlook Add-in' -or
            $text -ieq 'Meetling.OutlookAddIn.MeetlingAddIn' -or
            $text -ieq '{4BB84EF2-9D83-4710-BDBA-7CBFD6939B48}') { return $true }
        # Only a complete DLL file name identifies our assembly; no substring match.
        try { if ([IO.Path]::GetFileName($text) -ieq 'Meetling.OutlookAddIn.dll') { return $true } }
        catch { }
    }
    return $false
}

try {
    if ($Mode -eq 'Commit') {
        if (Test-Path -LiteralPath $BackupPath) { Remove-Item -LiteralPath $BackupPath -Force }
        exit 0
    }
    if ($Mode -eq 'Rollback') {
        if (-not (Test-Path -LiteralPath $BackupPath)) { exit 0 }
        # Windows PowerShell 5.1 returns the JSON array as one pipeline object.
        # Assign it directly so foreach visits individual records, not a nested array.
        $records = Get-Content -LiteralPath $BackupPath -Raw | ConvertFrom-Json
        foreach ($record in $records) {
            $key = $root.CreateSubKey([string]$record.Path)
            try {
                if ($record.Exists) {
                    $kind = [Microsoft.Win32.RegistryValueKind][Enum]::Parse([Microsoft.Win32.RegistryValueKind], [string]$record.Kind)
                    $value = $record.Value
                    if ($kind -eq [Microsoft.Win32.RegistryValueKind]::Binary) { $value = [Convert]::FromBase64String([string]$record.Value) }
                    if ($kind -eq [Microsoft.Win32.RegistryValueKind]::MultiString) { $value = [string[]]$record.Value }
                    $key.SetValue([string]$record.Name, $value, $kind)
                } else { $key.DeleteValue([string]$record.Name, $false) }
            } finally { $key.Dispose() }
        }
        Remove-Item -LiteralPath $BackupPath -Force
        Write-Output 'Meetling activation state restored after rollback.'
        exit 0
    }

    if (Get-Process OUTLOOK -ErrorAction SilentlyContinue) { throw 'Bitte Outlook vor der Installation vollstaendig schliessen.' }
    # Administrator-managed add-in policies remain authoritative.
    foreach ($hive in @([Microsoft.Win32.RegistryHive]::CurrentUser, [Microsoft.Win32.RegistryHive]::LocalMachine)) {
        $policyRoot = [Microsoft.Win32.RegistryKey]::OpenBaseKey($hive, $view)
        try {
            foreach ($version in @('14.0', '15.0', '16.0')) {
                $policy = $policyRoot.OpenSubKey("Software\Policies\Microsoft\Office\$version\Outlook\Resiliency\AddinList")
                if ($null -ne $policy) {
                    try { if ([string]$policy.GetValue($progId, '') -eq '0') { throw 'Meetling ist durch eine Unternehmensrichtlinie deaktiviert. Bitte die IT kontaktieren.' } }
                    finally { $policy.Dispose() }
                }
            }
        } finally { $policyRoot.Dispose() }
    }

    $records = [Collections.Generic.List[object]]::new()
    $loadPath = "Software\Microsoft\Office\Outlook\Addins\$progId"
    $loadKey = $root.OpenSubKey($loadPath)
    if ($null -eq $loadKey) { throw 'Meetling COM registration is missing.' }
    try {
        $exists = $loadKey.GetValueNames() -contains 'LoadBehavior'
        $records.Add([pscustomobject]@{ Path=$loadPath; Name='LoadBehavior'; Exists=$exists; Kind= $(if ($exists) { $loadKey.GetValueKind('LoadBehavior').ToString() } else { 'DWord' }); Value=$loadKey.GetValue('LoadBehavior') })
    } finally { $loadKey.Dispose() }
    foreach ($version in @('14.0', '15.0', '16.0')) {
        foreach ($list in @('DisabledItems', 'CrashingAddinList')) {
            $path = "Software\Microsoft\Office\$version\Outlook\Resiliency\$list"
            $key = $root.OpenSubKey($path)
            if ($null -eq $key) { continue }
            try {
                foreach ($name in $key.GetValueNames()) {
                    $kind = $key.GetValueKind($name)
                    $value = $key.GetValue($name)
                    $ours = if ($list -eq 'CrashingAddinList') { $name -ieq $progId } else { $kind -eq [Microsoft.Win32.RegistryValueKind]::Binary -and (Test-MeetlingDisabledItem $value) }
                    if ($ours) {
                        $saved = if ($kind -eq [Microsoft.Win32.RegistryValueKind]::Binary) { [Convert]::ToBase64String($value) } else { $value }
                        $records.Add([pscustomobject]@{ Path=$path; Name=$name; Exists=$true; Kind=$kind.ToString(); Value=$saved })
                    }
                }
            } finally { $key.Dispose() }
        }
    }
    # Snapshot before making changes. MSI rollback runs while this script still exists.
    ConvertTo-Json -InputObject @($records.ToArray()) -Depth 4 | Set-Content -LiteralPath $BackupPath -Encoding UTF8
    foreach ($record in $records) {
        $key = $root.OpenSubKey($record.Path, $true)
        try {
            if ($record.Path -eq $loadPath) { $key.SetValue('LoadBehavior', 3, [Microsoft.Win32.RegistryValueKind]::DWord) }
            else { $key.DeleteValue($record.Name, $false) }
        } finally { $key.Dispose() }
    }
    Write-Output 'Meetling activated for the next Outlook start. Other add-ins and policies unchanged.'
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
} finally { $root.Dispose() }
