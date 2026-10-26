#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'VstoRuntime.psm1') -Force
$testRoot = Join-Path (Split-Path $PSScriptRoot -Parent) ('artifacts/vsto-tests-' + [Guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $testRoot
try {
    & (Get-Module VstoRuntime) {
        param($testRoot)
        function Assert($condition, $message) { if (!$condition) { throw $message } }
        $state = @{ Downloads = 0; Signature = 'Valid'; Publisher = 'Microsoft Corporation'; Version = '10.0.60912.00'; DownloadFails = $false; Content = 'runtime' }
        $fixture = Join-Path $testRoot 'fixture'
        Set-Content -LiteralPath $fixture -Value 'runtime'
        $sha256 = (Get-FileHash -LiteralPath $fixture -Algorithm SHA256).Hash
        function Get-AuthenticodeSignature {
            param($LiteralPath)
            $signer = [pscustomobject]@{ Publisher = $state.Publisher }
            $signer | Add-Member ScriptMethod GetNameInfo { param($kind, $issuer) $this.Publisher }
            @{ Status = $state.Signature; SignerCertificate = $signer }
        }
        function Get-Item { param($LiteralPath) @{ VersionInfo = @{ FileVersion = $state.Version } } }
        function Invoke-WebRequest {
            param($Uri, $OutFile, $ErrorAction)
            Assert ($Uri -eq 'https://example.invalid/vstor_redist.exe') 'Unexpected download URL.'
            $state.Downloads++
            Set-Content -LiteralPath $OutFile -Value $state.Content
            if ($state.DownloadFails) { throw 'Network unavailable' }
        }
        $downloadModule = Get-Module DependencyDownload
        try {
            # Downloads now run inside the shared module; keep signature/version mocks here.
            & (Get-Module DependencyDownload) {
                param($downloadMock)
                Set-Item -Path Function:script:Invoke-WebRequest -Value $downloadMock
            } ${function:Invoke-WebRequest}
            function Resolve-Test($name) {
                Resolve-WordLensVstoRuntime -ToolsDirectory (Join-Path $testRoot $name) -DownloadUrl 'https://example.invalid/vstor_redist.exe' -Version '10.0.60912.00' -Sha256 $sha256
            }
            function Assert-Failure($action, $pattern) {
                $message = ''
                try { $null = & $action } catch { $message = $_.Exception.Message }
                Assert ($message -like $pattern) "Expected failure '$pattern', got '$message'."
            }
            function Assert-Empty($name) {
                Assert (@(Get-ChildItem -LiteralPath (Join-Path $testRoot $name) -File).Count -eq 0) "Failed download left files: $name"
            }
            $runtime = Resolve-Test '中文 cache'
            Assert ([IO.Path]::IsPathFullyQualified($runtime) -and (Test-Path -LiteralPath $runtime)) 'Resolver must return an existing absolute path.'
            Assert ($state.Downloads -eq 1) 'First preparation must download once.'
            $state.DownloadFails = $true
            $null = Resolve-Test '中文 cache'
            Assert ($state.Downloads -eq 1) 'Valid cache must work offline.'
            $manual = Join-Path $testRoot 'manual'
            $null = New-Item -ItemType Directory -Path $manual
            Copy-Item -LiteralPath $fixture -Destination (Join-Path $manual 'vstor_redist.exe')
            $null = Resolve-Test 'manual'
            Assert ($state.Downloads -eq 1) 'Valid manually prepared cache should be reused.'
            Assert-Failure { Resolve-Test 'network' } '*Network unavailable*'
            Assert-Empty 'network'
            $state.DownloadFails = $false
            $state.Content = 'corrupted'
            Assert-Failure { Resolve-Test 'hash' } '*SHA256 mismatch*'
            Assert-Empty 'hash'
            $state.Content = 'runtime'
            $state.Signature = 'NotTrusted'
            Assert-Failure { Resolve-Test 'signature' } '*Microsoft Authenticode validation failed*'
            Assert-Empty 'signature'
            $state.Signature = 'Valid'
            $state.Publisher = 'Another publisher'
            Assert-Failure { Resolve-Test 'publisher' } '*Microsoft Authenticode validation failed*'
            Assert-Empty 'publisher'
            $state.Publisher = 'Microsoft Corporation'
            $state.Version = '10.0.0.0'
            Assert-Failure { Resolve-Test 'version' } '*version mismatch*'
            Assert-Empty 'version'
            $downloads = $state.Downloads
            Assert-Failure { Resolve-Test 'manual' } '*cache validation failed*Remove*version mismatch*'
            $state.Version = '10.0.60912.00'
            $state.Signature = 'NotTrusted'
            Assert-Failure { Resolve-Test 'manual' } '*cache validation failed*Authenticode*'
            $state.Signature = 'Valid'
            Set-Content -LiteralPath $runtime -Value 'corrupted'
            Assert-Failure { Resolve-Test '中文 cache' } '*cache validation failed*Remove*SHA256 mismatch*'
            Assert ($state.Downloads -eq $downloads) 'Invalid cache must stop without downloading or overwriting.'
            Assert ((Get-Content -LiteralPath $runtime -Raw).Trim() -eq 'corrupted') 'Invalid cache must be preserved for explicit removal.'
            Write-Output 'VSTO Runtime bootstrap tests passed.'
        } finally {
            & $downloadModule { Remove-Item Function:Invoke-WebRequest }
        }
    } $testRoot
} finally {
    $temporaryRoot = [IO.Path]::GetFullPath((Join-Path (Split-Path $PSScriptRoot -Parent) 'artifacts')) + [IO.Path]::DirectorySeparatorChar
    if (![IO.Path]::GetFullPath($testRoot).StartsWith($temporaryRoot, [StringComparison]::OrdinalIgnoreCase)) { throw 'Test cleanup path escapes artifacts.' }
    Remove-Item -LiteralPath $testRoot -Recurse -Force
}
