#Requires -Version 7.0
[CmdletBinding()]
param([switch] $Offline)

$ErrorActionPreference = 'Stop'
# The VSTO MSBuild tasks load Hosting from the .NET Framework GAC.
$hosting = Join-Path $env:windir 'Microsoft.NET/assembly/GAC_MSIL/Microsoft.VisualStudio.Tools.Applications.Hosting/v4.0_10.0.0.0__b03f5f7f11d50a3a/Microsoft.VisualStudio.Tools.Applications.Hosting.dll'
$needsVsto = !(Test-Path -LiteralPath $hosting -PathType Leaf)
$prerequisites = Join-Path (Split-Path $PSScriptRoot) 'artifacts/installer/prerequisites'
if ($Offline -or $needsVsto) {
    & (Join-Path $PSScriptRoot 'Get-InstallerPrerequisites.ps1') -Directory $prerequisites -VstoOnly:(!$Offline)
}
if ($needsVsto) {
    $installer = Join-Path $prerequisites 'vstor_redist.exe'
    $process = Start-Process -FilePath $installer -ArgumentList '/q', '/norestart' -Wait -PassThru
    if ($process.ExitCode -notin 0, 3010) {
        throw "VSTO Runtime setup failed with exit code $($process.ExitCode)."
    }
}
if (!(Test-Path -LiteralPath $hosting -PathType Leaf)) {
    throw 'VSTO Runtime setup did not register Microsoft.VisualStudio.Tools.Applications.Hosting in the GAC.'
}
Write-Host "VSTO Hosting version: $((Get-Item -LiteralPath $hosting).VersionInfo.FileVersion)"
