#Requires -Version 7.0
$ErrorActionPreference = 'Stop'

function Test-WordLensCertificateIdentity {
    param($Certificate)
    return ($Certificate.Subject -ceq 'CN=WordLens Local Development' -and
        $Certificate.Issuer -ceq $Certificate.Subject -and
        @($Certificate.EnhancedKeyUsageList | Where-Object { [string]$_.ObjectId -eq '1.3.6.1.5.5.7.3.3' }).Count -gt 0)
}

function Test-WordLensSigningCertificate {
    param($Certificate)
    $now = Get-Date
    return ((Test-WordLensCertificateIdentity $Certificate) -and $Certificate.HasPrivateKey -and
        $Certificate.PublicKey.Oid.Value -eq '1.2.840.113549.1.1.1' -and
        $Certificate.NotBefore -le $now -and $Certificate.NotAfter -gt $now.AddDays(7))
}

function Resolve-WordLensSigningCertificate {
    param([string]$CertificateThumbprint)
    if ($CertificateThumbprint) {
        if ($CertificateThumbprint -notmatch '^[0-9a-fA-F]{40}$') { throw 'Invalid signing certificate thumbprint.' }
        $certificate = Get-Item -LiteralPath "Cert:\CurrentUser\My\$CertificateThumbprint" -ErrorAction Stop
        if (!(Test-WordLensSigningCertificate $certificate)) {
            throw 'The specified certificate must be a WordLens Local Development self-signed RSA code-signing certificate with a private key and more than seven days remaining.'
        }
    } else {
        $certificate = Get-ChildItem -LiteralPath 'Cert:\CurrentUser\My' |
            Where-Object { Test-WordLensSigningCertificate $_ } |
            Sort-Object NotAfter, Thumbprint -Descending | Select-Object -First 1
        if (!$certificate) {
            $certificate = & (Join-Path $PSScriptRoot 'New-SigningCertificate.ps1') -Force
        }
    }
    Write-Host "Signing certificate: $($certificate.Thumbprint) ($($certificate.Subject))"
    return $certificate
}

Export-ModuleMember -Function Test-WordLensCertificateIdentity, Resolve-WordLensSigningCertificate
