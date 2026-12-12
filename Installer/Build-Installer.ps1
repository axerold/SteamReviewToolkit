#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidatePattern('^(0|[1-9][0-9]{0,2})\.(0|[1-9][0-9]{0,2})\.(0|[1-9][0-9]{0,4})$')]
    [string] $Version,

    [Parameter(Mandatory)]
    [ValidatePattern('^[A-Fa-f0-9]{40}$')]
    [string] $ManifestCertificateThumbprint,

    [string] $PrerequisitesDirectory,
    [uri] $ReleaseTimestampUrl,
    [switch] $TestBuild,
    [switch] $MsiOnly
)

$ErrorActionPreference = 'Stop'
$parsedVersion = [version] $Version
if ($parsedVersion.Major -gt 255 -or $parsedVersion.Minor -gt 255 -or $parsedVersion.Build -gt 65535) {
    throw 'MSI requires version fields within 255.255.65535.'
}
# Rebuilding the same version keeps its MSI identity. A new version gets a new product code.
$productCode = 'D83AC62F-C7EC-4616-B115-{0:X4}{1:X4}{2:X4}' -f $parsedVersion.Major, $parsedVersion.Minor, $parsedVersion.Build

$root = Split-Path $PSScriptRoot
$artifacts = Join-Path $root 'artifacts/installer'
$output = Join-Path $artifacts $Version
$payload = Join-Path $output 'addin'
$displayVersion = $Version
if ($TestBuild) {
    $displayVersion += '-test'
}
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Installer/vswhere.exe'
$officeComponents = 'Microsoft.VisualStudio.Component.TeamOffice.BuildTools', 'Microsoft.VisualStudio.Component.TeamOffice'
$msbuild = & $vswhere -latest -products '*' -requiresAny -requires $officeComponents -find 'MSBuild\Current\Bin\MSBuild.exe' |
    Select-Object -First 1
if (-not $msbuild) {
    throw 'Install Visual Studio Build Tools with the Office/SharePoint build tools component.'
}
$sdkVersion = & dotnet --version
$sdkInstallation = & dotnet --list-sdks | Where-Object { $_.StartsWith("$sdkVersion [") } | Select-Object -First 1
if (-not $sdkInstallation -or $sdkInstallation -notmatch '\[(.+)\]$') {
    throw 'The .NET SDK selected by dotnet was not found.'
}
$sdkPath = Join-Path $Matches[1] "$sdkVersion/Sdks"
$officePiaDirectory = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Shared/Visual Studio Tools for Office/PIA/Office15'

$packageSigningArguments = @()
if ($ReleaseTimestampUrl) {
    if ($ReleaseTimestampUrl.Scheme -ne 'https') {
        throw 'Release signing needs an HTTPS timestamp URL.'
    }
    $sdkBin = Join-Path ${env:ProgramFiles(x86)} 'Windows Kits/10/bin'
    $signTool = Get-ChildItem -LiteralPath $sdkBin -Directory | Where-Object Name -match '^\d+(\.\d+){3}$' |
        Sort-Object { [version] $_.Name } -Descending |
        ForEach-Object { Join-Path $_.FullName 'x64/signtool.exe' } |
        Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
    if (!$signTool) {
        throw 'Install the Windows SDK with SignTool.'
    }
    $packageSigningArguments = @(
        '-p:SignOutput=true', "-p:InstallerSignTool=$signTool"
        "-p:InstallerSigningThumbprint=$ManifestCertificateThumbprint", "-p:InstallerTimestampUrl=$ReleaseTimestampUrl"
    )
}

if (-not $MsiOnly) {
    if (-not $PrerequisitesDirectory) {
        $PrerequisitesDirectory = Join-Path $artifacts 'prerequisites'
    }
    $PrerequisitesDirectory = (Resolve-Path -LiteralPath $PrerequisitesDirectory).Path
    $minimumSizes = @{
        'NDP48-x86-x64-AllOS-ENU.exe' = 50MB
        'vstor_redist.exe' = 25MB
        'MicrosoftEdgeWebView2RuntimeInstallerX64.exe' = 80MB
    }
    foreach ($name in $minimumSizes.Keys) {
        $file = Get-Item -LiteralPath (Join-Path $PrerequisitesDirectory $name)
        $signature = Get-AuthenticodeSignature -LiteralPath $file.FullName
        if ($file.Length -lt $minimumSizes[$name] -or $signature.Status -ne 'Valid' -or
            $signature.SignerCertificate.Subject -notmatch '(?:^|,\s*)O=Microsoft Corporation(?:,|$)') {
            throw "Expected the signed Microsoft offline installer at '$($file.FullName)'."
        }
    }
}

$vstoArguments = @(
    (Join-Path $root 'SteamReviewToolkit.AddIn/SteamReviewToolkit.AddIn.csproj')
    '-restore', '-nologo', '-v:minimal', '-nodeReuse:false'
    '-p:Configuration=Release', '-p:BuildInstallerPayload=true', '-p:UpdateEnabled=false', '-p:MSBuildEnableWorkloadResolver=false'
    "-p:OutDir=$payload/", "-p:ApplicationVersion=$Version.0", "-p:InstallerDisplayVersion=$displayVersion"
    "-p:ManifestCertificateThumbprint=$ManifestCertificateThumbprint", "-p:OfficePiaDirectory=$officePiaDirectory"
)
if ($ReleaseTimestampUrl) {
    $vstoArguments += "-p:ManifestTimestampUrl=$ReleaseTimestampUrl"
}
$previousSdkPath = $env:MSBuildSDKsPath
try {
    $env:MSBuildSDKsPath = $sdkPath
    & $msbuild @vstoArguments
    if ($LASTEXITCODE -ne 0) {
        throw "VSTO build failed ($LASTEXITCODE)."
    }
}
finally {
    $env:MSBuildSDKsPath = $previousSdkPath
}

[xml] $deployment = Get-Content -LiteralPath (Join-Path $payload 'SteamReviewToolkit.AddIn.vsto') -Raw
if ($deployment.assembly.assemblyIdentity.version -ne "$Version.0" -or -not $deployment.assembly.Signature) {
    throw 'The VSTO deployment manifest is unsigned or does not match the installer version.'
}

$msiArguments = @(
    (Join-Path $PSScriptRoot 'Msi/SteamReviewToolkit.wixproj')
    '--no-incremental', '-c', 'Release', '-o', $output, "-p:PackageVersion=$Version"
    "-p:AddInDir=$payload", "-p:MsiProductCode=$productCode"
)
& dotnet build @msiArguments @packageSigningArguments
if ($LASTEXITCODE -ne 0) {
    throw "MSI build failed ($LASTEXITCODE)."
}

if (-not $MsiOnly) {
    $msi = Join-Path $output 'SteamReviewToolkit.msi'
    $bundleArguments = @(
        (Join-Path $PSScriptRoot 'Bundle/SteamReviewToolkit-Setup.wixproj')
        '--no-incremental', '-c', 'Release', '-o', $output, "-p:PackageVersion=$Version", "-p:MsiPath=$msi"
        "-p:PrerequisitesDir=$PrerequisitesDirectory"
    )
    & dotnet build @bundleArguments @packageSigningArguments
    if ($LASTEXITCODE -ne 0) {
        throw "Burn build failed ($LASTEXITCODE)."
    }
    Move-Item -LiteralPath (Join-Path $output 'SteamReviewToolkit-Setup.exe') -Destination (Join-Path $output "SteamReviewToolkit-Setup-$Version.exe") -Force
}
