#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'DependencyDownload.psm1') -Force
$testRoot = Join-Path (Split-Path $PSScriptRoot -Parent) ('artifacts/dependency-tests-' + [Guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $testRoot
try {
    & (Get-Module DependencyDownload) {
        param($testRoot)
        function Assert($condition, $message) { if (!$condition) { throw $message } }
        function Assert-Failure($action, $pattern) {
            $message = ''
            try { $null = & $action } catch { $message = $_.Exception.Message }
            Assert ($message -like $pattern) "Expected '$pattern', got '$message'."
        }
        $state = @{ Downloads = 0; Validations = 0; Content = 'payload'; NetworkFails = $false; ValidationFails = $false }
        $fixture = Join-Path $testRoot 'fixture'
        Set-Content -LiteralPath $fixture -Value 'payload'
        $sha256 = (Get-FileHash -LiteralPath $fixture -Algorithm SHA256).Hash
        function Invoke-WebRequest {
            param($Uri, $OutFile, $ErrorAction)
            Assert ($Uri -eq 'https://example.invalid/dependency.exe') 'Unexpected URL.'
            $state.Downloads++
            Set-Content -LiteralPath $OutFile -Value $state.Content
            if ($state.NetworkFails) { throw 'Network unavailable' }
        }
        function Resolve-Test($name, $hash = $sha256) {
            Resolve-WordLensDependencyDownload -Name 'Test dependency' `
                -CachePath (Join-Path $testRoot "$name/dependency.exe") `
                -DownloadUrl 'https://example.invalid/dependency.exe' -Sha256 $hash -ValidateFile {
                    param($Path)
                    Assert (Test-Path -LiteralPath $Path -PathType Leaf) 'Callback must receive an existing file.'
                    $state.Validations++
                    if ($state.ValidationFails) { throw 'Publisher/version rejected' }
                    'Callback output must not escape'
                }
        }
        $cached = Resolve-Test '中文 cache' $sha256.ToLowerInvariant()
        Assert ([IO.Path]::IsPathFullyQualified($cached) -and (Test-Path -LiteralPath $cached)) 'Expected one absolute file path.'
        Assert ($state.Downloads -eq 1 -and $state.Validations -eq 1) 'First download must validate once.'
        $state.NetworkFails = $true
        $null = Resolve-Test '中文 cache'
        $manual = Join-Path $testRoot 'manual'
        $null = New-Item -ItemType Directory -Path $manual
        Copy-Item -LiteralPath $fixture -Destination (Join-Path $manual 'dependency.exe')
        $null = Resolve-Test 'manual'
        Assert ($state.Downloads -eq 1 -and $state.Validations -eq 3) 'Offline and manual caches must be validated without download.'
        Assert-Failure { Resolve-Test 'network' } '*download or validation failed*Network unavailable*'
        $state.NetworkFails = $false
        $state.Content = 'corrupted'
        $validations = $state.Validations
        Assert-Failure { Resolve-Test 'hash' } '*SHA256 mismatch*'
        Assert ($state.Validations -eq $validations) 'Hash must be checked before the callback.'
        $state.Content = 'payload'
        $state.ValidationFails = $true
        Assert-Failure { Resolve-Test 'callback' } '*Publisher/version rejected*'
        $downloads = $state.Downloads
        Assert-Failure { Resolve-Test 'manual' } '*cache validation failed*Remove*dependency.exe*Publisher/version rejected*'
        $state.ValidationFails = $false
        Set-Content -LiteralPath $cached -Value 'corrupted'
        Assert-Failure { Resolve-Test '中文 cache' } "*cache validation failed*Remove '$cached'*SHA256 mismatch*"
        Assert ($state.Downloads -eq $downloads) 'Invalid cache must not trigger download.'
        Assert ((Get-Content -LiteralPath $cached -Raw).Trim() -eq 'corrupted') 'Invalid cache must not be overwritten.'
        foreach ($hash in @('abc', ('G' * 64), ('A' * 63), ('A' * 65))) {
            Assert-Failure { Resolve-Test 'invalid-parameter' $hash } '*Sha256*'
        }
        Assert (!(Test-Path -LiteralPath (Join-Path $testRoot 'invalid-parameter'))) 'Invalid parameters must fail before creating files.'
        foreach ($name in @('network', 'hash', 'callback')) {
            Assert (@(Get-ChildItem -LiteralPath (Join-Path $testRoot $name) -Force).Count -eq 0) "Failed download left files: $name"
        }
        Assert (@(Get-ChildItem -LiteralPath $testRoot -Recurse -Filter '*.download').Count -eq 0) 'Temporary download files leaked.'
        Write-Output 'Dependency download tests passed.'
    } $testRoot
} finally {
    $artifacts = [IO.Path]::GetFullPath((Join-Path (Split-Path $PSScriptRoot -Parent) 'artifacts')) + [IO.Path]::DirectorySeparatorChar
    if (![IO.Path]::GetFullPath($testRoot).StartsWith($artifacts, [StringComparison]::OrdinalIgnoreCase)) { throw 'Test cleanup path escapes artifacts.' }
    Remove-Item -LiteralPath $testRoot -Recurse -Force
}
