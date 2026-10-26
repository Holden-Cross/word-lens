#Requires -Version 7.0
[CmdletBinding()]
param([string]$CertificateThumbprint)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
$null = & (Join-Path $PSScriptRoot 'Initialize-Environment.ps1') -CertificateThumbprint $CertificateThumbprint
& dotnet format (Join-Path $repo 'WordLens.sln') --no-restore
if ($LASTEXITCODE -ne 0) { throw "Code formatting failed with exit code $LASTEXITCODE." }
