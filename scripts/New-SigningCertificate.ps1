#Requires -Version 7.0
<#
.SYNOPSIS
Creates a new WordLens signing certificate without replacing existing certificates.
.EXAMPLE
.\scripts\New-SigningCertificate.ps1
.EXAMPLE
.\scripts\New-SigningCertificate.ps1 -Force
.EXAMPLE
.\scripts\New-SigningCertificate.ps1 -Force -ValidDays 730
#>
[CmdletBinding()]
param(
    [switch]$Force,
    [ValidateRange(1, [int]::MaxValue)]
    [int]$ValidDays
)

$ErrorActionPreference = 'Stop'
if (!$Force) {
    $existing = Get-ChildItem -LiteralPath 'Cert:\CurrentUser\My' |
        Where-Object { $_.Subject -ceq 'CN=WordLens Local Development' } |
        Select-Object -First 1
    if ($existing) { throw 'A WordLens Local Development certificate already exists. Creating another requires -Force. Run New-SigningCertificate.ps1 -Force to create a certificate.' }
}

$now = Get-Date
try {
    $notAfter = if ($PSBoundParameters.ContainsKey('ValidDays')) { $now.AddDays($ValidDays) } else { $now.AddYears(1) }
} catch {
    throw 'ValidDays exceeds the supported certificate expiration date range.'
}

New-SelfSignedCertificate -Type CodeSigningCert -Subject 'CN=WordLens Local Development' `
    -CertStoreLocation 'Cert:\CurrentUser\My' -KeyAlgorithm RSA -KeyLength 3072 `
    -HashAlgorithm SHA256 -KeyExportPolicy NonExportable -NotAfter $notAfter
