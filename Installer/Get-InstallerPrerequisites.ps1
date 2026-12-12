#Requires -Version 7.0
[CmdletBinding()]
param(
    [string] $Directory = (Join-Path (Split-Path $PSScriptRoot) 'artifacts/installer/prerequisites'),
    [switch] $VstoOnly
)

$ErrorActionPreference = 'Stop'
$packages = @(
    @{
        File = 'NDP48-x86-x64-AllOS-ENU.exe'
        Url = 'https://download.microsoft.com/download/f/3/a/f3a6af84-da23-40a5-8d1c-49cc10c8e76f/NDP48-x86-x64-AllOS-ENU.exe'
        Sha256 = '0A3A390C47E639D0F7FC65B21195FEE6B7F65B066F80F70C60FAB191D14B7E40'
    }
    @{
        File = 'vstor_redist.exe'
        Url = 'https://download.microsoft.com/download/5/d/2/5d24f8f8-efbb-4b63-aa33-3785e3104713/vstor_redist.exe'
        Sha256 = 'CFE1A40BBE4A50022DB2164ABDB0154984E2CECB761A23CDC81CB5754F6E0A18'
    }
    @{
        File = 'MicrosoftEdgeWebView2RuntimeInstallerX64.exe'
        Url = 'https://msedge.sf.dl.delivery.mp.microsoft.com/filestreamingservice/files/c9f98371-ad68-4ab8-b2d1-35c992a924bd/MicrosoftEdgeWebView2RuntimeInstallerX64.exe'
        Sha256 = 'E5B687C6AC28691E4D367F2F697E702F387CAC7D41C3EACB28A81AF1661AD81B'
    }
)
if ($VstoOnly) {
    $packages = $packages | Where-Object File -eq 'vstor_redist.exe'
}

$null = New-Item -Path $Directory -ItemType Directory -Force
foreach ($package in $packages) {
    $destination = Join-Path $Directory $package.File
    if ((Test-Path -LiteralPath $destination -PathType Leaf) -and
        (Get-FileHash -LiteralPath $destination).Hash -eq $package.Sha256) {
        Write-Host "Verified $($package.File)"
        continue
    }

    $download = "$destination.download"
    Write-Host "Downloading $($package.File)"
    & curl.exe --fail --location --silent --show-error --proto '=https' --proto-redir '=https' --retry 3 --max-time 240 --output $download $package.Url
    if ($LASTEXITCODE -ne 0) {
        throw "Download failed for $($package.File) ($LASTEXITCODE)."
    }
    if ((Get-FileHash -LiteralPath $download).Hash -ne $package.Sha256) {
        throw "Unexpected SHA-256 for $($package.File)."
    }
    Move-Item -LiteralPath $download -Destination $destination -Force
}
