#Requires -Version 7.0
<#
.SYNOPSIS
Removes the current user's WordLens development add-in registration.
.EXAMPLE
.\scripts\Unregister-AddIn.ps1 -WhatIf
.EXAMPLE
.\scripts\Unregister-AddIn.ps1
.EXAMPLE
.\scripts\Unregister-AddIn.ps1 -CleanCertificate
.EXAMPLE
.\scripts\Unregister-AddIn.ps1 -CleanCertificate:$false
#>
[CmdletBinding(SupportsShouldProcess)]
param([switch]$CleanCertificate)

$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'SigningCertificate.psm1') -Force
$registration = 'HKCU:\Software\Microsoft\Office\Word\Addins\WordLens.AddIn'

if (!(Test-Path -LiteralPath $registration)) {
    Write-Output 'WordLens is not registered for the current user. No registration to remove.'
}

if ((Test-Path -LiteralPath $registration) -and $PSCmdlet.ShouldProcess($registration, 'Remove WordLens add-in registration')) {
    # The fixed path targets only WordLens, never the parent Addins key.
    Remove-Item -LiteralPath $registration -Recurse -Force -Confirm:$false
    if (Test-Path -LiteralPath $registration) {
        throw 'WordLens add-in registration still exists after removal.'
    }
    Write-Output 'WordLens add-in registration removed for the current user.'
    Write-Output 'If Word is running, save your documents and close all Word windows. The change takes effect on the next start.'
}

if (!$PSBoundParameters.ContainsKey('CleanCertificate') -and !$WhatIfPreference) {
    $answer = Read-Host 'Delete WordLens Local Development certificates and private keys? Rebuilt installers with a new key require uninstalling the old version first. [y/N]'
    $CleanCertificate = $answer -match '^(?i:y|yes)$'
}
if ($CleanCertificate -or ($WhatIfPreference -and !$PSBoundParameters.ContainsKey('CleanCertificate'))) {
    foreach ($certificate in Get-ChildItem -LiteralPath 'Cert:\CurrentUser\My') {
        if (!(Test-WordLensCertificateIdentity $certificate)) { continue }
        $path = 'Cert:\CurrentUser\My\' + $certificate.Thumbprint
        if ($PSCmdlet.ShouldProcess($path, 'Remove WordLens certificate and private key')) {
            Remove-Item -LiteralPath $path -DeleteKey -Force -Confirm:$false
            Write-Output "Removed certificate: $path"
        }
    }
}
