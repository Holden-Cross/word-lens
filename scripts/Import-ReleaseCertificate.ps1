#Requires -Version 7.0
<#
.SYNOPSIS
Imports the two WORDLENS_SIGNING_PFX_* environment secrets for a release build.
.DESCRIPTION
Windows only. Validates the PFX in ephemeral memory before persisting its key in
CurrentUser\My for Visual Studio MSBuild. Outputs only the imported thumbprint.
Never creates a PFX file or generates a replacement certificate. Refuses to
replace an existing certificate. The caller owns cleanup on success:
Remove-Item -LiteralPath "Cert:\CurrentUser\My\$thumbprint" -DeleteKey -Force
Do not print environment secrets, enable transcription or upload signing props.
#>
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
if (!$IsWindows) { throw 'Release certificate import requires Windows.' }
if ([string]::IsNullOrWhiteSpace($env:WORDLENS_SIGNING_PFX_BASE64) -or
    [string]::IsNullOrEmpty($env:WORDLENS_SIGNING_PFX_PASSWORD)) {
    throw 'Both WORDLENS_SIGNING_PFX_BASE64 and WORDLENS_SIGNING_PFX_PASSWORD must be set.'
}
$bytes = $privateKey = $publicKey = $persisted = $store = $chain = $null
$certificates = [Security.Cryptography.X509Certificates.X509Certificate2Collection]::new()
$added = $false
try {
    try { $bytes = [Convert]::FromBase64String($env:WORDLENS_SIGNING_PFX_BASE64) }
    catch { throw 'Release signing secret is not valid Base64.' }
    try {
        $certificates.Import($bytes, $env:WORDLENS_SIGNING_PFX_PASSWORD,
            [Security.Cryptography.X509Certificates.X509KeyStorageFlags]::EphemeralKeySet)
    } catch { throw 'Cannot open release PFX. Check its content and password.' }
    if ($certificates.Count -ne 1) { throw 'Release PFX must contain exactly one signing certificate.' }
    $certificate = $certificates[0]
    Import-Module (Join-Path $PSScriptRoot 'SigningCertificate.psm1') -Force
    $now = Get-Date
    if (!(Test-WordLensCertificateIdentity $certificate) -or !$certificate.HasPrivateKey -or
        $certificate.PublicKey.Oid.Value -ne '1.2.840.113549.1.1.1' -or
        $certificate.NotBefore -gt $now -or $certificate.NotAfter -le $now.AddDays(7)) {
        throw 'Release certificate must be a valid WordLens self-signed RSA code-signing certificate with a private key and more than seven days remaining.'
    }
    $privateKey = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($certificate)
    $publicKey = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($certificate)
    $challenge = [Security.Cryptography.RandomNumberGenerator]::GetBytes(32)
    $proof = $privateKey.SignData($challenge, [Security.Cryptography.HashAlgorithmName]::SHA256,
        [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    if ($privateKey.KeySize -lt 3072 -or !$publicKey.VerifyData($challenge, $proof,
        [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)) {
        throw 'Release certificate requires a matching RSA private key of at least 3072 bits.'
    }
    $chain = [Security.Cryptography.X509Certificates.X509Chain]::new()
    $chain.ChainPolicy.TrustMode = [Security.Cryptography.X509Certificates.X509ChainTrustMode]::CustomRootTrust
    $null = $chain.ChainPolicy.CustomTrustStore.Add($certificate)
    $chain.ChainPolicy.RevocationMode = [Security.Cryptography.X509Certificates.X509RevocationMode]::NoCheck
    $chain.ChainPolicy.DisableCertificateDownloads = $true
    if (!$chain.Build($certificate)) { throw 'Release certificate signature or extensions are invalid.' }
    $thumbprint = $certificate.Thumbprint
    if (Test-Path -LiteralPath "Cert:\CurrentUser\My\$thumbprint") {
        throw 'Release certificate already exists. Refusing to replace a certificate owned by another operation.'
    }
    $persisted = [Security.Cryptography.X509Certificates.X509Certificate2]::new(
        $bytes, $env:WORDLENS_SIGNING_PFX_PASSWORD,
        ([Security.Cryptography.X509Certificates.X509KeyStorageFlags]::UserKeySet -bor
            [Security.Cryptography.X509Certificates.X509KeyStorageFlags]::PersistKeySet))
    $store = [Security.Cryptography.X509Certificates.X509Store]::new('My', 'CurrentUser')
    $store.Open([Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite)
    $store.Add($persisted)
    $added = $true
    $null = Resolve-WordLensSigningCertificate -CertificateThumbprint $thumbprint
    $thumbprint
} catch {
    if ($added) {
        Remove-Item -LiteralPath "Cert:\CurrentUser\My\$thumbprint" -DeleteKey -Force -ErrorAction Stop
    } elseif ($persisted) {
        # PersistKeySet can create the key even if opening/adding to the store fails.
        $orphanKey = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($persisted)
        try {
            if ($orphanKey -is [Security.Cryptography.RSACng]) { $orphanKey.Key.Delete() }
            elseif ($orphanKey -is [Security.Cryptography.RSACryptoServiceProvider]) { $orphanKey.PersistKeyInCsp = $false; $orphanKey.Clear() }
        } finally { if ($orphanKey) { $orphanKey.Dispose() } }
    }
    throw
} finally {
    if ($store) { $store.Dispose() }
    if ($persisted) { $persisted.Dispose() }
    if ($chain) { $chain.Dispose() }
    if ($privateKey) { $privateKey.Dispose() }
    if ($publicKey) { $publicKey.Dispose() }
    foreach ($item in $certificates) { $item.Dispose() }
    if ($bytes) { [Array]::Clear($bytes, 0, $bytes.Length) }
}
