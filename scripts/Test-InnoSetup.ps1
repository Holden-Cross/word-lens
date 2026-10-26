#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'InnoSetup.psm1') -Force
$testRoot = Join-Path (Split-Path $PSScriptRoot -Parent) ('artifacts/inno-tests-' + [Guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $testRoot
try {
    & (Get-Module InnoSetup) {
        param($testRoot)
        function Assert($condition, $message) { if (!$condition) { throw $message } }
        $state = @{ Version = '7.1.0'; Downloads = 0; Deployments = 0; Signature = 'Valid'; Publisher = 'Pyrsys B.V.'; ExitCode = 0; DownloadFails = $false }
        $fixture = Join-Path $testRoot 'fixture'
        Set-Content -LiteralPath $fixture -Value $state.Version
        $sha256 = (Get-FileHash -LiteralPath $fixture -Algorithm SHA256).Hash
        $required = @('ISCC.exe', 'ISCmplr.dll', 'ISPP.dll', 'Default.isl', 'Setup.e32', 'SetupLdr.e32')
        function Test-InnoSetupVersion { param($Path, $Version) (Get-Content -LiteralPath $Path -Raw).Trim() -eq $Version }
        function Test-InnoSetupCompiler { param($Path, $Version) Test-InnoSetupVersion $Path $Version }
        function Get-AuthenticodeSignature {
            param($LiteralPath)
            $signer = [pscustomobject]@{ Publisher = $state.Publisher }
            $signer | Add-Member ScriptMethod GetNameInfo { param($kind, $issuer) $this.Publisher }
            @{ Status = $state.Signature; SignerCertificate = $signer }
        }
        function Invoke-WebRequest {
            param($Uri, $OutFile, $ErrorAction)
            $state.Downloads++
            Set-Content -LiteralPath $OutFile -Value $state.Version
            if ($state.DownloadFails) { throw 'Network unavailable' }
        }
        function Start-Process {
            param($FilePath, $ArgumentList, $WindowStyle, [switch]$Wait, [switch]$PassThru)
            $state.Deployments++
            Assert ($Wait -and $PassThru -and $WindowStyle -eq 'Hidden') 'Deployment must wait for a hidden process.'
            foreach ($flag in @('/PORTABLE=1', '/NOICONS', '/CURRENTUSER', '/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART', '/TASKS=""')) {
                Assert ($ArgumentList.Contains($flag)) "Missing deployment flag: $flag"
            }
            Assert ($ArgumentList -match '/DIR="([^"]+)"') 'Portable destination must be quoted.'
            foreach ($file in $required) { Set-Content -LiteralPath (Join-Path $Matches[1] $file) -Value $state.Version }
            @{ ExitCode = $state.ExitCode }
        }
        $downloadModule = Get-Module DependencyDownload
        try {
            # Downloads now run inside the shared module; keep signature/version mocks here.
            & (Get-Module DependencyDownload) {
                param($downloadMock)
                Set-Item -Path Function:script:Invoke-WebRequest -Value $downloadMock
            } ${function:Invoke-WebRequest}
            function Resolve-Test($name, $expectedHash = $sha256) {
                Resolve-WordLensInnoSetup -ToolsDirectory (Join-Path $testRoot $name) -Version $state.Version -DownloadUrl 'https://example.invalid/installer.exe' -Sha256 $expectedHash
            }
            function Assert-Failure($action, $pattern) {
                $message = ''
                try { $null = & $action } catch { $message = $_.Exception.Message }
                Assert ($message -like $pattern) "Expected failure '$pattern', got '$message'."
            }
            $iscc = Resolve-Test '中文 cache'
            Assert (Test-Path -LiteralPath $iscc) 'First preparation did not return the compiler.'
            Assert ($state.Downloads -eq 1 -and $state.Deployments -eq 1) 'First preparation must download and deploy once.'
            $state.DownloadFails = $true
            $null = Resolve-Test '中文 cache'
            Assert ($state.Downloads -eq 1 -and $state.Deployments -eq 1) 'Valid cache must work offline without deployment.'
            Set-Content -LiteralPath (Join-Path (Split-Path $iscc) 'ISPP.dll') -Value 'corrupted'
            $null = Resolve-Test '中文 cache'
            Assert ($state.Downloads -eq 1 -and $state.Deployments -eq 2) 'Corrupted cache must redeploy using the cached installer.'
            Remove-Item -LiteralPath (Join-Path (Split-Path $iscc) 'Default.isl')
            $null = Resolve-Test '中文 cache'
            Assert ($state.Deployments -eq 3) 'Missing compiler input must trigger repair.'
            Assert-Failure { Resolve-Test 'network-failure' } '*Network unavailable*'
            Assert (!(Get-ChildItem -LiteralPath (Join-Path $testRoot 'network-failure') -File)) 'Failed download left cached files.'
            $state.DownloadFails = $false
            $state.Signature = 'NotTrusted'
            Assert-Failure { Resolve-Test 'signature-failure' } '*publisher signature validation failed*'
            Assert ($state.Deployments -eq 3) 'Invalid installer was executed.'
            $state.Signature = 'Valid'
            $state.Publisher = 'Another publisher'
            Assert-Failure { Resolve-Test 'publisher-failure' } '*publisher signature validation failed*'
            $state.Publisher = 'Pyrsys B.V.'
            $wrongVersion = Join-Path $testRoot 'wrong-version'
            $null = New-Item -ItemType Directory -Path $wrongVersion
            Set-Content -LiteralPath (Join-Path $wrongVersion "innosetup-$($state.Version)-x64.exe") -Value '6.7.3'
            $wrongHash = (Get-FileHash -LiteralPath (Join-Path $wrongVersion "innosetup-$($state.Version)-x64.exe") -Algorithm SHA256).Hash
            Assert-Failure { Resolve-Test 'wrong-version' $wrongHash } '*installer version mismatch*'
            Assert ($state.Deployments -eq 3) 'Wrong publisher or version installer was executed.'
            $state.ExitCode = 5
            Assert-Failure { Resolve-Test 'deployment-failure' } '*exit code 5*'
            Assert (!(Test-Path -LiteralPath (Join-Path $testRoot "deployment-failure/inno-setup-$($state.Version)-x64/.complete.json"))) 'Failed deployment marked complete.'
            $state.ExitCode = 0
            $state.Signature = 'NotTrusted'
            Assert-Failure { Resolve-Test 'deployment-failure' } '*publisher signature validation failed*'
            $state.Signature = 'Valid'
            $deployments = $state.Deployments
            $downloads = $state.Downloads
            $marker = Join-Path (Split-Path $iscc) '.complete.json'
            $manifest = Get-Content -LiteralPath $marker -Raw | ConvertFrom-Json
            Assert ($manifest.InstallerSha256 -eq $sha256) 'Deployment must record installer SHA256.'
            $state.DownloadFails = $true
            $null = Resolve-Test '中文 cache' $sha256.ToLowerInvariant()
            Assert ($state.Deployments -eq $deployments -and $state.Downloads -eq $downloads) 'Valid manifest and lowercase SHA256 must allow offline reuse.'
            $changedHash = '0' * 64
            Assert-Failure { Resolve-Test '中文 cache' $changedHash } '*cache validation failed*Remove*SHA256 mismatch*'
            Assert ($state.Deployments -eq $deployments -and $state.Downloads -eq $downloads) 'Changed expected digest must not reuse the deployment or execute installer.'
            $installer = Join-Path (Split-Path (Split-Path $iscc)) "innosetup-$($state.Version)-x64.exe"
            Set-Content -LiteralPath $installer -Value 'corrupted'
            Remove-Item -LiteralPath (Join-Path (Split-Path $iscc) 'Default.isl')
            Assert-Failure { Resolve-Test '中文 cache' } '*cache validation failed*Remove*SHA256 mismatch*'
            Assert ((Get-Content -LiteralPath $installer -Raw).Trim() -eq 'corrupted') 'Invalid installer cache must be preserved.'
            Assert ($state.Deployments -eq $deployments -and $state.Downloads -eq $downloads) 'Corrupt installer must not download or deploy.'
            $state.DownloadFails = $false
            Assert-Failure { Resolve-Test 'download-hash-failure' $changedHash } '*SHA256 mismatch*'
            Assert (@(Get-ChildItem -LiteralPath (Join-Path $testRoot 'download-hash-failure') -Force).Count -eq 0) 'Hash failure left downloaded files.'
            Assert ($state.Deployments -eq $deployments) 'Downloaded installer with wrong hash must never execute.'
            $repository = Join-Path $testRoot 'repository & tools'
            $null = New-Item -ItemType Directory -Path (Join-Path $repository 'installer')
            $previousPath = $null
            foreach ($version in @('7.2.3', '7.3.4')) {
                $state.Version = $version
                Set-Content -LiteralPath $fixture -Value $state.Version
                $configuredHash = (Get-FileHash -LiteralPath $fixture -Algorithm SHA256).Hash
                @{ InnoSetup = @{ Version = $version; Url = 'https://example.invalid/configured.exe'; Sha256 = $configuredHash } } |
                    ConvertTo-Json | Set-Content -LiteralPath (Join-Path $repository 'installer/Dependencies.json')
                $configuredPath = Resolve-WordLensRepositoryInnoSetup -Repository $repository
                Assert ($configuredPath -eq (Join-Path $repository "artifacts/installer-tools/inno-setup-$version-x64/ISCC.exe")) 'Repository tools must follow the configured version.'
                Assert ($configuredPath -ne $previousPath) 'Changed configuration must select a different directory.'
                $previousPath = $configuredPath
                $downloads = $state.Downloads
                $deployments = $state.Deployments
                $state.DownloadFails = $true
                $null = Resolve-WordLensRepositoryInnoSetup -Repository $repository
                Assert ($state.Downloads -eq $downloads -and $state.Deployments -eq $deployments) 'Repository entry must reuse a valid cache offline.'
                $state.DownloadFails = $false
            }
            Write-Output 'Inno Setup bootstrap tests passed.'
        } finally {
            & $downloadModule { Remove-Item Function:Invoke-WebRequest }
        }
    } $testRoot
} finally {
    # Only remove the unique test directory beneath this repository's artifacts directory.
    $artifacts = [IO.Path]::GetFullPath((Join-Path (Split-Path $PSScriptRoot -Parent) 'artifacts')) + [IO.Path]::DirectorySeparatorChar
    if (![IO.Path]::GetFullPath($testRoot).StartsWith($artifacts, [StringComparison]::OrdinalIgnoreCase)) { throw 'Test cleanup path escapes artifacts.' }
    Remove-Item -LiteralPath $testRoot -Recurse -Force
}
