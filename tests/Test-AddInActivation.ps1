# Sourced only inside the disposable CI standard-user profile.
if ($env:GITHUB_ACTIONS -ne 'true') { throw 'Activation fixtures are restricted to GitHub Actions.' }
$activationView = if ($Architecture -eq 'x86') { [Microsoft.Win32.RegistryView]::Registry32 } else { [Microsoft.Win32.RegistryView]::Registry64 }
$activationLoadPath = 'Software\Microsoft\Office\Outlook\Addins\Meetling.OutlookAddIn'
$activationRecords = @(
    @{ Name='MeetlingSmokeOwnName'; Own=$true; Dll='mscoree.dll'; Friendly='Meetling-Konferenzen' },
    @{ Name='MeetlingSmokeOwnPath'; Own=$true; Dll='C:\Old package (test)\Meetling.OutlookAddIn.dll'; Friendly='Old display name' },
    @{ Name='MeetlingSmokeForeign'; Own=$false; Dll='C:\Other\OtherAddIn.dll'; Friendly='Other Add-in' },
    @{ Name='MeetlingSmokeSharedClr'; Own=$false; Dll='mscoree.dll'; Friendly='Other managed add-in' },
    @{ Name='MeetlingSmokeSimilar'; Own=$false; Dll='Meetling.OutlookAddIn.Other.dll'; Friendly='Meetling-Konferenzen Other' }
)
foreach ($record in $activationRecords) {
    $dll = [Text.Encoding]::Unicode.GetBytes($record.Dll + [char]0)
    $name = [Text.Encoding]::Unicode.GetBytes($record.Friendly + [char]0)
    $record.Bytes = [byte[]]([BitConverter]::GetBytes(1) + [BitConverter]::GetBytes($dll.Length) + [BitConverter]::GetBytes($name.Length) + $dll + $name)
}
function Set-MeetlingDisabledFixture {
    $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $activationView)
    try {
        $key = $root.CreateSubKey($activationLoadPath)
        try { $key.SetValue('LoadBehavior', 2, [Microsoft.Win32.RegistryValueKind]::DWord) } finally { $key.Dispose() }
        foreach ($version in @('14.0', '15.0', '16.0')) {
            $key = $root.CreateSubKey("Software\Microsoft\Office\$version\Outlook\Resiliency\DisabledItems")
            try {
                foreach ($record in $activationRecords) { $key.SetValue($record.Name, $record.Bytes, [Microsoft.Win32.RegistryValueKind]::Binary) }
                # Malformed/unknown records must remain untouched, including odd lengths.
                $key.SetValue('MeetlingSmokeUnknown', [byte[]]@(1, 2, 3), [Microsoft.Win32.RegistryValueKind]::Binary)
            } finally { $key.Dispose() }
            $key = $root.CreateSubKey("Software\Microsoft\Office\$version\Outlook\Resiliency\CrashingAddinList")
            try {
                $key.SetValue('Meetling.OutlookAddIn', 42, [Microsoft.Win32.RegistryValueKind]::DWord)
                $key.SetValue('Other.AddIn', 77, [Microsoft.Win32.RegistryValueKind]::DWord)
            } finally { $key.Dispose() }
        }
    } finally { $root.Dispose() }
}
function Assert-MeetlingActivation([bool] $Enabled, [switch] $AfterUninstall) {
    $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $activationView)
    try {
        if (-not $AfterUninstall) {
            $key = $root.OpenSubKey($activationLoadPath)
            try {
                $expected = if ($Enabled) { 3 } else { 2 }
                if ($null -eq $key -or $key.GetValue('LoadBehavior') -ne $expected) { throw "LoadBehavior must be $expected" }
            } finally { if ($null -ne $key) { $key.Dispose() } }
        }
        foreach ($version in @('14.0', '15.0', '16.0')) {
            $key = $root.OpenSubKey("Software\Microsoft\Office\$version\Outlook\Resiliency\DisabledItems")
            try {
                foreach ($record in $activationRecords) {
                    $actual = $key.GetValue($record.Name)
                    if ($record.Own -and $Enabled) {
                        if ($null -ne $actual) { throw 'Meetling remains in DisabledItems.' }
                    } elseif ($null -eq $actual -or [Convert]::ToBase64String($actual) -ne [Convert]::ToBase64String($record.Bytes)) {
                        throw "DisabledItems data was not preserved: $($record.Name)"
                    }
                }
                if ([Convert]::ToBase64String($key.GetValue('MeetlingSmokeUnknown')) -ne 'AQID') { throw 'Unknown disabled item was changed.' }
            } finally { $key.Dispose() }
            $key = $root.OpenSubKey("Software\Microsoft\Office\$version\Outlook\Resiliency\CrashingAddinList")
            try {
                $own = $key.GetValue('Meetling.OutlookAddIn')
                if (($Enabled -and $null -ne $own) -or (-not $Enabled -and $own -ne 42)) { throw 'Unexpected Meetling crash marker.' }
                if ($key.GetValue('Other.AddIn') -ne 77) { throw 'Foreign crash marker was changed.' }
            } finally { $key.Dispose() }
        }
    } finally { $root.Dispose() }
}
