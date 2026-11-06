#Requires -Version 7.0
<#
.SYNOPSIS
Creates an independent release signing secret entirely in memory.
.DESCRIPTION
Run from a normal PowerShell 7 terminal (without transcription or output
redirection). Enter and confirm a PFX password, or press Enter to generate a random
password without a confirmation prompt. The generated password is printed as
WORDLENS_SIGNING_PFX_PASSWORD=...; manually entered passwords are not printed.
The PFX is printed as WORDLENS_SIGNING_PFX_BASE64=... on standard output.
Copy only the value after each NAME= prefix into the matching secret in GitHub
Settings > Secrets and variables > Actions. Save the entered or generated password
as WORDLENS_SIGNING_PFX_PASSWORD. No GitHub CLI is required.

No PFX file, clipboard entry or certificate-store entry is created. Terminal
scrollback/transcripts and operating-system memory paging can retain secrets;
clear terminal history after uploading. Managed strings cannot be reliably wiped.
Generate once, then reuse the GitHub secrets across releases. Generating again
changes the signing key and requires existing users to uninstall before upgrading.
.EXAMPLE
.\scripts\New-ReleaseSigningSecret.ps1
.EXAMPLE
.\scripts\New-ReleaseSigningSecret.ps1 -ValidDays 1825
#>
[CmdletBinding()]
param([ValidateRange(8, 36500)][int]$ValidDays = 1095)
$ErrorActionPreference = 'Stop'
$password = $confirmation = $rsa = $certificate = $pfx = $randomBytes = $generatedPassword = $null
$passwordPointer = $confirmationPointer = [IntPtr]::Zero
try {
    $password = Read-Host 'PFX password (press Enter to generate automatically)' -AsSecureString
    if ($password.Length -eq 0) {
        $password.Dispose()
        $randomBytes = [Security.Cryptography.RandomNumberGenerator]::GetBytes(32)
        $generatedPassword = [Convert]::ToBase64String($randomBytes)
        $password = ConvertTo-SecureString -String $generatedPassword -AsPlainText -Force
    } else {
        $confirmation = Read-Host 'Confirm PFX password' -AsSecureString
        $passwordPointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($password)
        $confirmationPointer = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($confirmation)
        $different = $password.Length -bxor $confirmation.Length
        for ($i = 0; $i -lt [Math]::Min($password.Length, $confirmation.Length); $i++) {
            $different = $different -bor (
                [Runtime.InteropServices.Marshal]::ReadInt16($passwordPointer, $i * 2) -bxor
                [Runtime.InteropServices.Marshal]::ReadInt16($confirmationPointer, $i * 2))
        }
        if ($different -ne 0) { throw 'PFX passwords do not match.' }
    }
    $rsa = [Security.Cryptography.RSA]::Create(3072)
    $request = [Security.Cryptography.X509Certificates.CertificateRequest]::new(
        'CN=WordLens Local Development', $rsa,
        [Security.Cryptography.HashAlgorithmName]::SHA256, [Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $usages = [Security.Cryptography.OidCollection]::new()
    $null = $usages.Add([Security.Cryptography.Oid]::new('1.3.6.1.5.5.7.3.3'))
    $request.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($usages, $true))
    $request.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509KeyUsageExtension]::new(
        [Security.Cryptography.X509Certificates.X509KeyUsageFlags]::DigitalSignature, $true))
    $request.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509BasicConstraintsExtension]::new($false, $false, 0, $true))
    $now = [DateTimeOffset]::UtcNow
    $certificate = $request.CreateSelfSigned($now.AddMinutes(-5), $now.AddDays($ValidDays))
    $pfx = $certificate.Export([Security.Cryptography.X509Certificates.X509ContentType]::Pfx, $password)
    Write-Information "Release certificate: $($certificate.Thumbprint); expires $($certificate.NotAfter.ToUniversalTime().ToString('u'))." -InformationAction Continue
    Write-Information 'Copy each value after NAME= to the matching GitHub secret. Keep these secrets for future releases.' -InformationAction Continue
    if ($generatedPassword) {
        Write-Information "WORDLENS_SIGNING_PFX_PASSWORD=$generatedPassword" -InformationAction Continue
    }
    "WORDLENS_SIGNING_PFX_BASE64=$([Convert]::ToBase64String($pfx))"
} finally {
    if ($passwordPointer -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($passwordPointer) }
    if ($confirmationPointer -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($confirmationPointer) }
    if ($pfx) { [Array]::Clear($pfx, 0, $pfx.Length) }
    if ($randomBytes) { [Array]::Clear($randomBytes, 0, $randomBytes.Length) }
    $generatedPassword = $null
    if ($certificate) { $certificate.Dispose() }
    if ($rsa) { $rsa.Dispose() }
    if ($password) { $password.Dispose() }
    if ($confirmation) { $confirmation.Dispose() }
}
