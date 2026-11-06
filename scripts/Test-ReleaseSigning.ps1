#Requires -Version 7.0
<#
.SYNOPSIS
Tests release signing with disposable fixtures, never production secrets.
#>
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$generator = Join-Path $PSScriptRoot 'New-ReleaseSigningSecret.ps1'
$importer = Join-Path $PSScriptRoot 'Import-ReleaseCertificate.ps1'
$oldBase64 = $env:WORDLENS_SIGNING_PFX_BASE64
$oldPassword = $env:WORDLENS_SIGNING_PFX_PASSWORD
$ownedThumbprint = $decoded = $certificate = $privateKey = $publicKey = $null
$fixturePassword = 'WordLens-disposable-fixture-password!'
function Assert($condition, $message) {
    if (!$condition) { throw $message }
    Write-Host "PASS $message"
}
function Assert-Failure([scriptblock]$Action, [string]$Pattern) {
    $message = ''
    try { $null = & $Action } catch { $message = $_.Exception.Message }
    Assert ($message -like $Pattern) "Failure reports $Pattern"
}
function Get-StoreThumbprints {
    return (@(Get-ChildItem -LiteralPath 'Cert:\CurrentUser\My' | Sort-Object Thumbprint | ForEach-Object Thumbprint) -join ',')
}
function New-FixtureSecret {
    param([string]$Subject = 'CN=WordLens Local Development', [int]$Days = 365,
        [switch]$WithoutUsage, [switch]$Ec, [switch]$WeakRsa, [switch]$Future, [switch]$PublicOnly)
    $key = $cert = $null
    try {
        if ($Ec) {
            $key = [Security.Cryptography.ECDsa]::Create()
            $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new(
                $Subject, $key, [Security.Cryptography.HashAlgorithmName]::SHA256)
        } else {
            $key = [Security.Cryptography.RSA]::Create($(if ($WeakRsa) { 2048 } else { 3072 }))
            $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new(
                $Subject, $key, [Security.Cryptography.HashAlgorithmName]::SHA256,
                [Security.Cryptography.RSASignaturePadding]::Pkcs1)
        }
        if (!$WithoutUsage) {
            $usages = [Security.Cryptography.OidCollection]::new()
            $null = $usages.Add([Security.Cryptography.Oid]::new('1.3.6.1.5.5.7.3.3'))
            $request.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($usages, $true))
        }
        $now = [DateTimeOffset]::UtcNow
        $start = if ($Future) { $now.AddDays(1) } else { $now.AddMinutes(-5) }
        $cert = $request.CreateSelfSigned($start, $now.AddDays($Days))
        if ($PublicOnly) {
            $public = [Security.Cryptography.X509Certificates.X509Certificate2]::new($cert.RawData)
            try { $pfx = $public.Export([Security.Cryptography.X509Certificates.X509ContentType]::Pfx, $fixturePassword) }
            finally { $public.Dispose() }
        } else { $pfx = $cert.Export([Security.Cryptography.X509Certificates.X509ContentType]::Pfx, $fixturePassword) }
        try { [Convert]::ToBase64String($pfx) }
        finally { [Array]::Clear($pfx, 0, $pfx.Length) }
    } finally {
        if ($cert) { $cert.Dispose() }
        if ($key) { $key.Dispose() }
    }
}
try {
    $before = Get-StoreThumbprints
    # Mock only the interactive prompt; use the real certificate generation code.
    $promptState = @{ Password = $fixturePassword; Confirmation = $fixturePassword; Count = 0 }
    function Read-Host {
        param($Prompt, [switch]$AsSecureString)
        if (!$AsSecureString) { throw 'Passwords must be read as SecureString.' }
        $value = if ($promptState.Count++ % 2 -eq 0) { $promptState.Password } else { $promptState.Confirmation }
        if ($value.Length -eq 0) { return [Security.SecureString]::new() }
        ConvertTo-SecureString -String $value -AsPlainText -Force
    }
    $manualRecords = @(& $generator 6>&1)
    $output = @($manualRecords | Where-Object { $_ -is [string] })
    Assert ($promptState.Count -eq 2) 'Manual password requires confirmation'
    Assert (@($manualRecords | Where-Object {
        $_ -is [Management.Automation.InformationRecord] -and
        ([string]$_.MessageData).StartsWith('WORDLENS_SIGNING_PFX_PASSWORD=')
    }).Count -eq 0) 'Manual password is not printed'
    Assert ($output.Count -eq 1 -and $output[0].StartsWith('WORDLENS_SIGNING_PFX_BASE64=')) 'Generator outputs exactly one labeled PFX Base64 string'
    $generatedBase64 = $output[0].Substring('WORDLENS_SIGNING_PFX_BASE64='.Length)
    $decoded = [Convert]::FromBase64String($generatedBase64)
    $certificate = [Security.Cryptography.X509Certificates.X509Certificate2]::new(
        $decoded, $fixturePassword, [Security.Cryptography.X509Certificates.X509KeyStorageFlags]::EphemeralKeySet)
    Import-Module (Join-Path $PSScriptRoot 'SigningCertificate.psm1') -Force
    Assert (Test-WordLensCertificateIdentity $certificate) 'Generated certificate matches existing WordLens identity validation'
    Assert ($certificate.HasPrivateKey -and $certificate.SignatureAlgorithm.Value -eq '1.2.840.113549.1.1.11') 'PFX contains a SHA-256 RSA signing certificate with its private key'
    Assert ([Math]::Abs(($certificate.NotAfter.ToUniversalTime() - [DateTime]::UtcNow).TotalDays - 1095) -lt 0.01) 'Default lifetime is 1095 days'
    $privateKey = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($certificate)
    $publicKey = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($certificate)
    $challenge = [Text.Encoding]::UTF8.GetBytes('WordLens signing round trip')
    $signature = $privateKey.SignData($challenge, [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    Assert ($privateKey.KeySize -eq 3072 -and $publicKey.VerifyData($challenge, $signature,
        [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)) 'Generated private key matches the certificate public key'
    Assert ((Get-StoreThumbprints) -ceq $before) 'Generation does not change the certificate store'

    $customOutput = @(& $generator -ValidDays 30)
    $customBytes = [Convert]::FromBase64String($customOutput[0].Substring('WORDLENS_SIGNING_PFX_BASE64='.Length))
    $custom = $null
    try {
        $custom = [Security.Cryptography.X509Certificates.X509Certificate2]::new(
            $customBytes, $fixturePassword, [Security.Cryptography.X509Certificates.X509KeyStorageFlags]::EphemeralKeySet)
        Assert ([Math]::Abs(($custom.NotAfter.ToUniversalTime() - [DateTime]::UtcNow).TotalDays - 30) -lt 0.01) 'Explicit lifetime is honored'
        Assert ($custom.Thumbprint -ne $certificate.Thumbprint) 'Each generation creates an independent release identity'
    } finally {
        if ($custom) { $custom.Dispose() }
        [Array]::Clear($customBytes, 0, $customBytes.Length)
    }
    $promptState.Password = ''; $promptState.Confirmation = ''
    $previousAutoPassword = $null
    foreach ($attempt in 1..2) {
        $promptState.Count = 0
        # Capture the information stream so disposable passwords never reach test logs.
        $autoRecords = @(& $generator 6>&1)
        $autoOutput = @($autoRecords | Where-Object { $_ -is [string] })
        $passwordRecords = @($autoRecords | Where-Object {
            $_ -is [Management.Automation.InformationRecord] -and
            ([string]$_.MessageData).StartsWith('WORDLENS_SIGNING_PFX_PASSWORD=')
        })
        Assert ($promptState.Count -eq 1) 'Empty input generates a password without confirmation'
        Assert ($autoOutput.Count -eq 1 -and $autoOutput[0].StartsWith('WORDLENS_SIGNING_PFX_BASE64=') -and
            $passwordRecords.Count -eq 1) 'Automatic mode prints labeled password and PFX values'
        $passwordIndex = [Array]::IndexOf($autoRecords, $passwordRecords[0])
        Assert ($passwordIndex -ge 0 -and $passwordIndex + 1 -lt $autoRecords.Count -and
            $autoRecords[$passwordIndex + 1] -ceq $autoOutput[0]) 'Password and PFX lines are consecutive and in the expected order'
        $autoPassword = ([string]$passwordRecords[0].MessageData).Substring('WORDLENS_SIGNING_PFX_PASSWORD='.Length)
        Assert ([Convert]::FromBase64String($autoPassword).Length -eq 32) 'Generated password contains 32 random bytes'
        if ($previousAutoPassword) { Assert ($autoPassword -cne $previousAutoPassword) 'Automatic passwords differ between invocations' }
        $autoBytes = [Convert]::FromBase64String($autoOutput[0].Substring('WORDLENS_SIGNING_PFX_BASE64='.Length))
        $autoCertificate = $null
        try {
            $autoCertificate = [Security.Cryptography.X509Certificates.X509Certificate2]::new(
                $autoBytes, $autoPassword, [Security.Cryptography.X509Certificates.X509KeyStorageFlags]::EphemeralKeySet)
            Assert ($autoCertificate.HasPrivateKey) 'Printed automatic password decrypts the generated PFX'
        } finally {
            if ($autoCertificate) { $autoCertificate.Dispose() }
            [Array]::Clear($autoBytes, 0, $autoBytes.Length)
        }
        $previousAutoPassword = $autoPassword
    }
    Assert ((Get-StoreThumbprints) -ceq $before) 'Automatic password generation does not change the certificate store'
    $promptState.Count = 0
    $promptState.Password = $fixturePassword; $promptState.Confirmation = 'different'
    Assert-Failure { & $generator } '*passwords do not match*'
    Assert-Failure { & $generator -ValidDays 7 } '*ValidDays*'
    Remove-Item Function:Read-Host

    $env:WORDLENS_SIGNING_PFX_BASE64 = ''
    $env:WORDLENS_SIGNING_PFX_PASSWORD = $fixturePassword
    Assert-Failure { & $importer } '*Both WORDLENS_SIGNING*'
    $env:WORDLENS_SIGNING_PFX_BASE64 = $generatedBase64
    $env:WORDLENS_SIGNING_PFX_PASSWORD = ''
    Assert-Failure { & $importer } '*Both WORDLENS_SIGNING*'
    $env:WORDLENS_SIGNING_PFX_PASSWORD = $fixturePassword
    $env:WORDLENS_SIGNING_PFX_BASE64 = 'invalid-base64!'
    Assert-Failure { & $importer } '*not valid Base64*'
    $env:WORDLENS_SIGNING_PFX_BASE64 = [Convert]::ToBase64String([byte[]](1, 2, 3))
    Assert-Failure { & $importer } '*Cannot open release PFX*'
    $env:WORDLENS_SIGNING_PFX_BASE64 = $generatedBase64
    $env:WORDLENS_SIGNING_PFX_PASSWORD = 'wrong-password'
    Assert-Failure { & $importer } '*Cannot open release PFX*'
    $env:WORDLENS_SIGNING_PFX_PASSWORD = $fixturePassword
    foreach ($options in @(
        @{ Subject = 'CN=Other' }, @{ Days = 6 }, @{ WithoutUsage = $true },
        @{ Ec = $true }, @{ Future = $true }, @{ PublicOnly = $true }
    )) {
        $env:WORDLENS_SIGNING_PFX_BASE64 = New-FixtureSecret @options
        Assert-Failure { & $importer } '*must be a valid WordLens*'
    }
    $env:WORDLENS_SIGNING_PFX_BASE64 = New-FixtureSecret -WeakRsa
    Assert-Failure { & $importer } '*at least 3072 bits*'
    $collection = [Security.Cryptography.X509Certificates.X509Certificate2Collection]::new()
    $publicCertificate = [Security.Cryptography.X509Certificates.X509Certificate2]::new($certificate.RawData)
    $null = $collection.Add($publicCertificate)
    $otherBytes = [Convert]::FromBase64String((New-FixtureSecret -PublicOnly))
    $other = $multiPfx = $null
    try {
        $other = [Security.Cryptography.X509Certificates.X509Certificate2]::new(
            $otherBytes, $fixturePassword, [Security.Cryptography.X509Certificates.X509KeyStorageFlags]::EphemeralKeySet)
        $null = $collection.Add($other)
        $multiPfx = $collection.Export([Security.Cryptography.X509Certificates.X509ContentType]::Pfx, $fixturePassword)
        $env:WORDLENS_SIGNING_PFX_BASE64 = [Convert]::ToBase64String($multiPfx)
        Assert-Failure { & $importer } '*exactly one signing certificate*'
    } finally {
        if ($other) { $other.Dispose() }
        $publicCertificate.Dispose()
        [Array]::Clear($otherBytes, 0, $otherBytes.Length)
        if ($multiPfx) { [Array]::Clear($multiPfx, 0, $multiPfx.Length) }
    }
    Assert ((Get-StoreThumbprints) -ceq $before) 'Rejected imports do not persist certificates'
    $env:WORDLENS_SIGNING_PFX_BASE64 = $generatedBase64
    # Track ownership before invocation so even unexpected output cannot leak a fixture.
    $ownedThumbprint = $certificate.Thumbprint
    $result = @(& $importer)
    Assert ($result.Count -eq 1 -and $result[0] -eq $ownedThumbprint) 'Import outputs only the expected thumbprint'
    $null = Resolve-WordLensSigningCertificate -CertificateThumbprint $ownedThumbprint
    Assert (Test-Path -LiteralPath "Cert:\CurrentUser\My\$ownedThumbprint") 'Imported certificate is available to the existing build resolver'
    Assert-Failure { & $importer } '*already exists*'
    Assert (Test-Path -LiteralPath "Cert:\CurrentUser\My\$ownedThumbprint") 'Duplicate rejection preserves the existing certificate'
    Remove-Item -LiteralPath "Cert:\CurrentUser\My\$ownedThumbprint" -DeleteKey -Force
    $ownedThumbprint = $null
    Assert ((Get-StoreThumbprints) -ceq $before) 'Cleanup restores the original certificate store'
    Write-Host 'All release signing tests passed.'
} finally {
    if (Test-Path Function:Read-Host) { Remove-Item Function:Read-Host }
    if ($ownedThumbprint -and (Test-Path -LiteralPath "Cert:\CurrentUser\My\$ownedThumbprint")) {
        Remove-Item -LiteralPath "Cert:\CurrentUser\My\$ownedThumbprint" -DeleteKey -Force
    }
    if ($privateKey) { $privateKey.Dispose() }
    if ($publicKey) { $publicKey.Dispose() }
    if ($certificate) { $certificate.Dispose() }
    if ($decoded) { [Array]::Clear($decoded, 0, $decoded.Length) }
    $env:WORDLENS_SIGNING_PFX_BASE64 = $oldBase64
    $env:WORDLENS_SIGNING_PFX_PASSWORD = $oldPassword
}
