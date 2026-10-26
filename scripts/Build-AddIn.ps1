#Requires -Version 7.0
[CmdletBinding()]
param([string]$CertificateThumbprint)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
$environment = & (Join-Path $PSScriptRoot 'Initialize-Environment.ps1') -CertificateThumbprint $CertificateThumbprint
$installation = $environment.VisualStudio
$msbuild = $installation.MSBuildPath
$CertificateThumbprint = $environment.Certificate.Thumbprint
# Standard VSTO debug build registers this local add-in and its signed manifest for this user.
# It does not add a root certificate or modify global Office trust policy.
& $msbuild (Join-Path $repo 'src/WordLens.AddIn/WordLens.AddIn.csproj') /m:1 /p:Configuration=Debug `
    "/p:ManifestCertificateThumbprint=$CertificateThumbprint" "/p:VSToolsPath=$(Split-Path (Split-Path $installation.OfficeTargetsPath -Parent) -Parent)" /p:UseSharedCompilation=false /v:minimal
if ($LASTEXITCODE -ne 0) { throw 'VSTO build failed.' }
