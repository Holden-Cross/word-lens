#Requires -Version 7.0
<#
.SYNOPSIS
Removes WordLens development registrations, certificates, build outputs and known temporary files.
.EXAMPLE
.\scripts\Clean-Development.ps1 -WhatIf
.EXAMPLE
.\scripts\Clean-Development.ps1
#>
[CmdletBinding(SupportsShouldProcess)]
param()

$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'DevelopmentCleanup.psm1') -Force
Invoke-WordLensDevelopmentCleanup -Repository (Split-Path $PSScriptRoot -Parent) `
    -TemporaryDirectory ([IO.Path]::GetTempPath()) `
    -LocalApplicationData ([Environment]::GetFolderPath('LocalApplicationData')) `
    @PSBoundParameters
