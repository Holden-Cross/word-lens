#Requires -Version 7.0
<#
.SYNOPSIS
Prepares signing, Office references and restored packages for development tools.
#>
[CmdletBinding()]
param(
    [string]$CertificateThumbprint,
    [ValidateSet('Debug', 'Release')][string]$Configuration = 'Debug'
)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $PSScriptRoot 'SigningCertificate.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'OfficePia.psm1') -Force
$certificate = Resolve-WordLensSigningCertificate -CertificateThumbprint $CertificateThumbprint
$artifacts = Join-Path $repo 'artifacts'
$null = New-Item -ItemType Directory -Path $artifacts -Force
$signing = '<Project><PropertyGroup><ManifestCertificateThumbprint>' + $certificate.Thumbprint + '</ManifestCertificateThumbprint></PropertyGroup></Project>'
Set-Content -LiteralPath (Join-Path $artifacts 'WordLens.Signing.props') -Value $signing -Encoding utf8
$visualStudio = Resolve-WordLensVisualStudio
$pia = Resolve-WordLensOfficePia -VisualStudioRoots @($visualStudio.InstallationPath)
Write-WordLensOfficeProps -Pia $pia -Repository $repo
$vsToolsPath = Split-Path (Split-Path $visualStudio.OfficeTargetsPath -Parent) -Parent
$previousOutputEncoding = [Console]::OutputEncoding
try {
    # MSBuild emits UTF-8 when redirected; PowerShell must use the same encoding to decode it.
    [Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
    # Keep native logs out of the success stream, which contains only the context object.
    & $visualStudio.MSBuildPath (Join-Path $repo 'WordLens.sln') /t:Restore /m:1 /v:minimal `
        "/p:Configuration=$Configuration" "/p:VSToolsPath=$vsToolsPath" | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Package restore failed with exit code $LASTEXITCODE." }
} finally {
    [Console]::OutputEncoding = $previousOutputEncoding
}
[pscustomobject]@{
    Certificate = $certificate
    VisualStudio = $visualStudio
}
