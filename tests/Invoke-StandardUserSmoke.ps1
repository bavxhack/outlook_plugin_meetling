# CI driver only. Never included in installation packages.
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][ValidateSet('x86', 'x64')][string] $Architecture,
    [Parameter(Mandatory = $true)][string] $PackageDirectory,
    [Parameter(Mandatory = $true)][string] $HarnessDirectory,
    [Parameter(Mandatory = $true)][string] $MsiPath
)
$ErrorActionPreference = 'Stop'
if ($env:GITHUB_ACTIONS -ne 'true') { throw 'This disposable-account driver is restricted to GitHub Actions.' }
$userName = 'MtSmoke' + [Guid]::NewGuid().ToString('N').Substring(0, 8)
$password = ConvertTo-SecureString ([Guid]::NewGuid().ToString('N') + '!aA1') -AsPlainText -Force
$root = Join-Path $env:PUBLIC $userName
$installerPolicy = $null
$policyChanged = $false
try {
    # Windows Server defaults can block unmanaged per-user MSIs (1625).
    # This CI-only driver temporarily models a client machine allowing user installs;
    # the child remains a standard user. Never enable AlwaysInstallElevated.
    $installerPolicy = [Microsoft.Win32.Registry]::LocalMachine.CreateSubKey('Software\Policies\Microsoft\Windows\Installer')
    $hadDisableMsi = $installerPolicy.GetValueNames() -contains 'DisableMSI'
    if ($hadDisableMsi) {
        $originalDisableMsi = $installerPolicy.GetValue('DisableMSI')
        $originalDisableMsiKind = $installerPolicy.GetValueKind('DisableMSI')
    }
    $installerPolicy.SetValue('DisableMSI', 0, [Microsoft.Win32.RegistryValueKind]::DWord)
    $policyChanged = $true
    New-LocalUser -Name $userName -Password $password -AccountNeverExpires | Out-Null
    $usersGroup = Get-LocalGroup -SID ([Security.Principal.SecurityIdentifier]::new('S-1-5-32-545'))
    Add-LocalGroupMember -Group $usersGroup -Member $userName
    New-Item -ItemType Directory -Path "$root\package (Outlook test)", "$root\harness" -Force | Out-Null
    Copy-Item "$PackageDirectory\*" "$root\package (Outlook test)" -Recurse -Force
    Copy-Item "$HarnessDirectory\*" "$root\harness" -Recurse -Force
    Copy-Item -LiteralPath $MsiPath -Destination "$root\Meetling.msi"
    Copy-Item (Join-Path $PSScriptRoot 'Run-InstalledSmoke.ps1') "$root\Run.ps1"
    Copy-Item (Join-Path $PSScriptRoot 'Test-MsiUserInterface.ps1') $root
    Copy-Item (Join-Path $PSScriptRoot 'Test-AddInActivation.ps1') $root
    # Grant access only to this disposable test directory and this test account.
    & icacls.exe $root /grant ("${userName}:(OI)(CI)M") /T /Q | Out-Null
    if ($LASTEXITCODE -ne 0) { throw 'Test directory ACL setup failed.' }
    $credential = [Management.Automation.PSCredential]::new("$env:COMPUTERNAME\$userName", $password)
    $ps = if ($Architecture -eq 'x86') { "$env:WINDIR\SysWOW64\WindowsPowerShell\v1.0\powershell.exe" } else { "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe" }
    $child = Start-Process -FilePath $ps -Credential $credential -LoadUserProfile -Wait -PassThru -WorkingDirectory $root -ArgumentList @(
        '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$root\Run.ps1`"", '-Architecture', $Architecture, '-DisposableCiProfile'
    ) -RedirectStandardOutput "$root\stdout.log" -RedirectStandardError "$root\stderr.log"
    Get-Content "$root\stdout.log"
    Get-Content "$root\stderr.log"
    if (Test-Path "$root\COM-diagnosis.txt") { Get-Content "$root\COM-diagnosis.txt" }
    $preview = Join-Path $root 'server-picker-preview.png'
    if (Test-Path $preview) { Copy-Item $preview (Join-Path (Split-Path $PackageDirectory -Parent) "server-picker-$Architecture.png") -Force }
    if ($child.ExitCode -ne 0) { throw "Standard-user COM smoke test failed: $($child.ExitCode)" }
} finally {
    try {
        if ($policyChanged) {
            if ($hadDisableMsi) { $installerPolicy.SetValue('DisableMSI', $originalDisableMsi, $originalDisableMsiKind) }
            else { $installerPolicy.DeleteValue('DisableMSI', $false) }
        }
    } finally {
        if ($null -ne $installerPolicy) { $installerPolicy.Dispose() }
        Remove-LocalUser -Name $userName -ErrorAction SilentlyContinue
        if (Test-Path $root) { Remove-Item $root -Recurse -Force }
    }
}
