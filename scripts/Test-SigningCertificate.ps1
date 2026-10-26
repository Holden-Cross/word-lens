#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'SigningCertificate.psm1') -Force
$module = Get-Module SigningCertificate
& $module {
    $certificateTestState = @{}
    $creationScript = Join-Path $PSScriptRoot 'New-SigningCertificate.ps1'
    function Assert($condition, $message) { if (!$condition) { throw $message } }
    function New-TestCertificate($thumbprint, $days = 365) {
        [pscustomobject]@{
            Subject = 'CN=WordLens Local Development'; Issuer = 'CN=WordLens Local Development'
            HasPrivateKey = $true; NotBefore = (Get-Date).AddDays(-1); NotAfter = (Get-Date).AddDays($days)
            Thumbprint = $thumbprint; PublicKey = @{ Oid = @{ Value = '1.2.840.113549.1.1.1' } }
            EnhancedKeyUsageList = @(@{ ObjectId = '1.3.6.1.5.5.7.3.3' })
        }
    }
    function Get-ChildItem { param($LiteralPath) $certificateTestState.candidates }
    function Get-Item { param($LiteralPath, $ErrorAction) $certificateTestState.specified }
    function New-SelfSignedCertificate {
        param($Type, $Subject, $CertStoreLocation, $KeyAlgorithm, $KeyLength, $HashAlgorithm, $KeyExportPolicy, $NotAfter)
        Assert ($Type -eq 'CodeSigningCert' -and $Subject -ceq 'CN=WordLens Local Development' -and
            $CertStoreLocation -eq 'Cert:\CurrentUser\My' -and $KeyAlgorithm -eq 'RSA' -and
            $KeyLength -eq 3072 -and $HashAlgorithm -eq 'SHA256' -and $KeyExportPolicy -eq 'NonExportable' -and
            $NotAfter -eq $certificateTestState.expectedExpiration) 'Wrong certificate creation options.'
        $certificateTestState.created++
        $result = New-TestCertificate ('C' * 40)
        $result.NotAfter = $NotAfter
        $result
    }
    try {
        $certificateTestState.created = 0
        $certificateTestState.testNow = [datetime]'2027-03-01T12:00:00'
        function Get-Date { $certificateTestState.testNow }
        $certificateTestState.expectedExpiration = $certificateTestState.testNow.AddYears(1)
        $certificateTestState.candidates = @(New-TestCertificate ('A' * 40))
        foreach ($arguments in @(@{}, @{ Force = $false })) {
            $message = ''
            try { $null = & $creationScript @arguments } catch { $message = $_.Exception.Message }
            Assert ($message -like '*requires -Force*') 'Missing or false Force must explain how to create a certificate.'
            Assert ($certificateTestState.created -eq 0) 'Missing Force created a certificate.'
        }
        # Expired certificates without a private key still count as an existing identity.
        $certificateTestState.candidates[0].NotAfter = $certificateTestState.testNow.AddDays(-1)
        $certificateTestState.candidates[0].HasPrivateKey = $false
        $failed = $false
        try { $null = & $creationScript } catch { $failed = $_.Exception.Message -like '*requires -Force*' }
        Assert $failed 'An expired existing certificate must still require Force.'
        Assert ($certificateTestState.created -eq 0) 'An expired existing certificate was silently replaced.'
        foreach ($arguments in @(@{}, @{ Force = $false })) {
            $certificateTestState.candidates = @()
            $result = & $creationScript @arguments
            Assert ($result.NotAfter -eq $certificateTestState.expectedExpiration) 'First creation without Force failed.'
        }
        $unrelated = New-TestCertificate ('B' * 40)
        $unrelated.Subject = 'CN=Other'
        $certificateTestState.candidates = @($unrelated)
        $null = & $creationScript
        Assert ($certificateTestState.created -eq 3) 'Unrelated certificates must not require Force.'
        $certificateTestState.created = 0
        foreach ($days in @(0, -1, 'invalid', [int]::MaxValue)) {
            $failed = $false
            try { $null = & $creationScript -Force -ValidDays $days } catch { $failed = $true }
            Assert $failed "Invalid ValidDays accepted: $days"
            Assert ($certificateTestState.created -eq 0) 'Invalid ValidDays created a certificate.'
        }
        $result = & $creationScript -Force
        Assert ($result.NotAfter -eq $certificateTestState.expectedExpiration) 'Default must be one calendar year.'
        $certificateTestState.expectedExpiration = $certificateTestState.testNow.AddDays(730)
        $result = & $creationScript -Force -ValidDays 730
        Assert ($result.NotAfter -eq $certificateTestState.expectedExpiration) 'Explicit validity must use days.'
        Assert ($certificateTestState.created -eq 2) 'Explicit creation must create each time.'
        # One calendar year and 365 days differ across leap day.
        $certificateTestState.expectedExpiration = $certificateTestState.testNow.AddDays(365)
        $result = & $creationScript -Force -ValidDays 365
        Assert ($result.NotAfter -ne $certificateTestState.testNow.AddYears(1)) 'Explicit days must not be treated as calendar years.'
        $certificateTestState.expectedExpiration = $certificateTestState.testNow.AddYears(1)
        $certificateTestState.created = 0
        $first = New-TestCertificate ('A' * 40)
        $latest = New-TestCertificate ('B' * 40) 730
        $certificateTestState.candidates = @($first, $latest)
        Assert ((Resolve-WordLensSigningCertificate).Thumbprint -eq $latest.Thumbprint) 'Must reuse latest certificate.'
        Assert ($certificateTestState.created -eq 0) 'Reuse must not create a certificate.'
        $certificateTestState.candidates = @()
        $null = Resolve-WordLensSigningCertificate
        Assert ($certificateTestState.created -eq 1) 'Missing certificate must be created.'
        $certificateTestState.candidates = @(New-TestCertificate ('A' * 40) 6)
        $null = Resolve-WordLensSigningCertificate
        Assert ($certificateTestState.created -eq 2) 'Near-expiry certificate must be replaced.'
        $certificateTestState.specified = $first
        Assert ((Resolve-WordLensSigningCertificate -CertificateThumbprint $first.Thumbprint).Thumbprint -eq $first.Thumbprint) 'Explicit certificate was not reused.'
        foreach ($property in @('Subject', 'Issuer', 'HasPrivateKey', 'NotBefore', 'NotAfter', 'PublicKey', 'EnhancedKeyUsageList')) {
            $certificateTestState.specified = New-TestCertificate ('A' * 40)
            switch ($property) {
                Subject { $certificateTestState.specified.Subject = 'CN=Other' }
                Issuer { $certificateTestState.specified.Issuer = 'CN=Other' }
                HasPrivateKey { $certificateTestState.specified.HasPrivateKey = $false }
                NotBefore { $certificateTestState.specified.NotBefore = (Get-Date).AddDays(1) }
                NotAfter { $certificateTestState.specified.NotAfter = (Get-Date).AddDays(6) }
                PublicKey { $certificateTestState.specified.PublicKey = @{ Oid = @{ Value = 'other' } } }
                EnhancedKeyUsageList { $certificateTestState.specified.EnhancedKeyUsageList = @() }
            }
            $failed = $false
            try { $null = Resolve-WordLensSigningCertificate -CertificateThumbprint ('A' * 40) } catch { $failed = $true }
            Assert $failed "Invalid $property accepted."
            $certificateTestState.candidates = @($certificateTestState.specified)
            $before = $certificateTestState.created
            $null = Resolve-WordLensSigningCertificate
            Assert ($certificateTestState.created -eq $before + 1) "Invalid $property automatically reused."
        }
        $failed = $false
        try { $null = Resolve-WordLensSigningCertificate -CertificateThumbprint 'invalid' } catch { $failed = $true }
        Assert $failed 'Malformed thumbprint accepted.'
    } finally {
        Remove-Item Function:Get-ChildItem, Function:Get-Item, Function:New-SelfSignedCertificate
        Remove-Item Function:Get-Date
    }
}

# Execute the real unregister entry point against in-memory registry and certificate mocks.
function Test-UnregisterScenario {
    param([hashtable]$Arguments, [bool]$Registered, [string]$Answer, [int]$ExpectedPrompts, [int]$ExpectedCertificates)
    $state = @{ RegistrationExists = $Registered; Prompts = 0; RemovedCertificates = 0 }
    function Test-Path { param($LiteralPath) return $state.RegistrationExists }
    function Get-ChildItem {
        param($LiteralPath)
        foreach ($subject in @('CN=WordLens Local Development', 'CN=Other')) {
            [pscustomobject]@{
                Subject = $subject; Issuer = $subject; Thumbprint = $subject
                NotAfter = (Get-Date).AddDays(-1); HasPrivateKey = $true
                EnhancedKeyUsageList = @(@{ ObjectId = '1.3.6.1.5.5.7.3.3' })
            }
        }
    }
    function Remove-Item {
        param($LiteralPath, [switch]$Recurse, [switch]$Force, [switch]$DeleteKey, [switch]$Confirm)
        if ($LiteralPath -like 'HKCU:*') { $state.RegistrationExists = $false }
        elseif ($LiteralPath -ceq 'Cert:\CurrentUser\My\CN=WordLens Local Development' -and $DeleteKey) {
            $state.RemovedCertificates++
        } else { throw "Unexpected deletion: $LiteralPath" }
    }
    # Shared state records operations without touching the real registry or store.
    function Read-Host { param($Prompt) $state.Prompts++; return $Answer }
    & (Join-Path $PSScriptRoot 'Unregister-AddIn.ps1') @Arguments
    if ($state.Prompts -ne $ExpectedPrompts -or $state.RemovedCertificates -ne $ExpectedCertificates) {
        throw "Unregister scenario failed: prompts=$($state.Prompts), deleted=$($state.RemovedCertificates)"
    }
    if (!$Arguments.WhatIf -and $state.RegistrationExists) { throw 'Registration was not removed.' }
}
Test-UnregisterScenario @{} $true 'yes' 1 1
Test-UnregisterScenario @{} $true '' 1 0
Test-UnregisterScenario @{} $false 'y' 1 1
Test-UnregisterScenario @{ CleanCertificate = $true } $true '' 0 1
Test-UnregisterScenario @{ CleanCertificate = $false } $true '' 0 0
Test-UnregisterScenario @{ CleanCertificate = $true } $false '' 0 1
Test-UnregisterScenario @{ CleanCertificate = $false } $false '' 0 0
Test-UnregisterScenario @{ WhatIf = $true } $true '' 0 0
Test-UnregisterScenario @{ WhatIf = $true; CleanCertificate = $true } $false '' 0 0
Test-UnregisterScenario @{ WhatIf = $true; CleanCertificate = $false } $true '' 0 0
Write-Output 'Signing certificate and unregister regression checks passed (mocked; no real certificates or registrations changed).'
