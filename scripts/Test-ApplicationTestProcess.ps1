#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
Import-Module (Join-Path $PSScriptRoot 'ApplicationTestProcess.psm1') -Force
$testRoot = Join-Path $repo ('artifacts/application-runner-tests-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $testRoot
function Assert($condition, $message) { if (-not $condition) { throw $message }; Write-Host "PASS $message" }
function Assert-Failure([scriptblock]$Action, [string]$Pattern) {
    $message = ''
    try { & $Action } catch { $message = $_.Exception.Message }
    Assert ($message -like $Pattern) "Expected failure '$Pattern', got '$message'"
}
try {
    $fixtureDirectory = Join-Path $testRoot '中文 fixture path'
    $null = New-Item -ItemType Directory -Path $fixtureDirectory
    $fixtureSource = Join-Path $fixtureDirectory 'Fixture.cs'
    $fixture = Join-Path $fixtureDirectory 'Fixture.exe'
    @'
using System;
using System.IO;
using System.Diagnostics;
using System.Threading;
class Fixture {
    static int Main(string[] args) {
        if (args.Length == 0) {
            string result = Environment.GetEnvironmentVariable("WORDLENS_RUNNER_FIXTURE_FAIL");
            if (result == "hang") { Console.WriteLine("PASS before shutdown hang"); Console.Out.Flush(); Thread.Sleep(60000); }
            return result == "1" ? 7 : 0;
        }
        string mode = args[0], state = args[1];
        if (mode == "retry" && File.Exists(state)) {
            int oldPid = int.Parse(File.ReadAllLines(state)[0]);
            try { using (var previous = Process.GetProcessById(oldPid)) { if (!previous.HasExited) return 9; } }
            catch (ArgumentException) { }
        }
        File.AppendAllText(state, Process.GetCurrentProcess().Id + Environment.NewLine);
        Console.WriteLine("PASS fixture output before exit");
        Console.Out.Flush();
        if (mode == "fail") return 7;
        if (mode == "arguments") return args.Length == 3 && args[2] == "中文 spaces \"quotes\" tail\\" ? 0 : 8;
        if (mode == "hang" || (mode == "retry" && File.ReadAllLines(state).Length == 1)) Thread.Sleep(60000);
        return 0;
    }
}
'@ | Set-Content -LiteralPath $fixtureSource -Encoding utf8
    $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    & $compiler /nologo /target:exe "/out:$fixture" $fixtureSource
    if ($LASTEXITCODE -ne 0) { throw 'Fixture compilation failed.' }
    $execution = @{ Path = $fixture; Name = 'Fixture'; WorkingDirectory = $fixtureDirectory; TimeoutSeconds = 1; RetryCount = 1; RetryDelaySeconds = 0 }

    $state = Join-Path $testRoot 'normal.txt'
    Invoke-WordLensApplicationTest @execution -Arguments @('normal', $state)
    Assert (@(Get-Content -LiteralPath $state).Count -eq 1) 'Normal success runs once'
    Invoke-WordLensApplicationTest @execution -Arguments @('arguments', (Join-Path $testRoot 'args.txt'), '中文 spaces "quotes" tail\')
    Assert $true 'Unicode, spaces, quotes and trailing slash survive argument passing'

    $state = Join-Path $testRoot 'failed.txt'
    Assert-Failure { Invoke-WordLensApplicationTest @execution -Arguments @('fail', $state) } '*exit code 7; not retrying*'
    Assert (@(Get-Content -LiteralPath $state).Count -eq 1) 'Nonzero exit does not retry'
    $state = Join-Path $testRoot 'retried.txt'
    $warnings = @()
    $execution.RetryDelaySeconds = 1
    $retryElapsed = [Diagnostics.Stopwatch]::StartNew()
    Invoke-WordLensApplicationTest @execution -Arguments @('retry', $state) -WarningVariable warnings
    Assert (@(Get-Content -LiteralPath $state).Count -eq 2 -and $warnings.Count -gt 0) 'Timeout retries only after old process exits and preserves warning on success'
    Assert ($retryElapsed.Elapsed.TotalSeconds -ge 2) 'Retry honors the configured delay'
    $execution.RetryDelaySeconds = 0
    $state = Join-Path $testRoot 'exhausted.txt'
    Assert-Failure { Invoke-WordLensApplicationTest @execution -Arguments @('hang', $state) } '*No timeout retries remain*'
    Assert (@(Get-Content -LiteralPath $state).Count -eq 2) 'PASS followed by hang exhausts exactly two attempts'
    foreach ($fixturePid in Get-Content -LiteralPath $state) {
        Assert ($null -eq (Get-Process -Id $fixturePid -ErrorAction SilentlyContinue)) "Timed-out fixture $fixturePid is gone"
    }
    $state = Join-Path $testRoot 'disabled.txt'
    $execution.RetryCount = 0
    Assert-Failure { Invoke-WordLensApplicationTest @execution -Arguments @('hang', $state) } '*No timeout retries remain*'
    Assert (@(Get-Content -LiteralPath $state).Count -eq 1) 'Zero retry count disables retries'
    $execution.RetryCount = 1
    Assert-Failure { Invoke-WordLensApplicationTest @execution -Path (Join-Path $testRoot 'missing.exe') } '*could not start*'
    foreach ($parameter in @('TimeoutSeconds', 'RetryCount', 'RetryDelaySeconds')) {
        $invalid = $execution.Clone()
        $invalid[$parameter] = -1
        Assert-Failure { Invoke-WordLensApplicationTest @invalid } "*'$parameter'*"
    }
    $invalid = $execution.Clone(); $invalid.TimeoutSeconds = 0
    Assert-Failure { Invoke-WordLensApplicationTest @invalid } "*'TimeoutSeconds'*"

    # Simulate an existing Word instance without touching the user's real Word processes.
    & (Get-Module ApplicationTestProcess) {
        param($execution, $state)
        function Get-Process { param($Name, $ErrorAction) [pscustomobject]@{ Id = 12345 } }
        $message = ''
        try { Invoke-WordLensApplicationTest @execution -Arguments @('hang', $state) -Word } catch { $message = $_.Exception.Message }
        if ($message -notlike '*Word processes remain (PID 12345)*') { throw "Unexpected Word cleanup result: $message" }
    } $execution (Join-Path $testRoot 'word.txt')
    Assert (@(Get-Content -LiteralPath (Join-Path $testRoot 'word.txt')).Count -eq 1) 'Residual Word process prevents retry'

    # Exercise Test-Application.ps1's real finally with isolated build/initialization fixtures.
    $isolatedRepo = Join-Path $testRoot 'isolated repo'
    $scripts = Join-Path $isolatedRepo 'scripts'
    $bin = Join-Path $isolatedRepo 'tests\WordLens.Tests\bin\Debug\net48'
    $null = New-Item -ItemType Directory -Path $scripts, $bin
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Test-Application.ps1'), (Join-Path $PSScriptRoot 'ApplicationTestProcess.psm1') -Destination $scripts
    Copy-Item -LiteralPath $fixture -Destination (Join-Path $bin 'WordLens.Tests.exe')
    @'
if (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'fail-initialization')) { throw 'Fixture initialization failed.' }
[pscustomobject]@{ Certificate = 'fixture'; VisualStudio = 'fixture' }
'@ | Set-Content -LiteralPath (Join-Path $scripts 'Initialize-Environment.ps1') -Encoding utf8
    $previousTemp = $env:TEMP; $previousTmp = $env:TMP; $previousLocation = (Get-Location).Path
    $previousFixtureFail = $env:WORDLENS_RUNNER_FIXTURE_FAIL
    try {
        function dotnet {
            if ($args -notcontains '--no-restore') { throw 'Application build must reuse restored packages.' }
            $global:LASTEXITCODE = 0
        }
        foreach ($fail in @('0', '1', 'hang')) {
            $env:WORDLENS_RUNNER_FIXTURE_FAIL = $fail
            if ($fail -eq 'hang') { Assert-Failure { & (Join-Path $scripts 'Test-Application.ps1') -TimeoutSeconds 1 -RetryCount 0 } '*No timeout retries remain*' }
            elseif ($fail -eq '1') { Assert-Failure { & (Join-Path $scripts 'Test-Application.ps1') } '*exit code 7*' }
            else { & (Join-Path $scripts 'Test-Application.ps1') }
            Assert ($env:TEMP -eq $previousTemp -and $env:TMP -eq $previousTmp -and (Get-Location).Path -eq $previousLocation) "Environment and location restored after fixture failure=$fail"
            Assert (@(Get-ChildItem -LiteralPath (Join-Path $isolatedRepo 'artifacts\test-temp') -Directory).Count -eq 0) "Temporary directory cleaned after fixture failure=$fail"
        }
        function dotnet { $global:LASTEXITCODE = 7 }
        Assert-Failure { & (Join-Path $scripts 'Test-Application.ps1') } '*Build failed*'
        Assert ($env:TEMP -eq $previousTemp -and $env:TMP -eq $previousTmp -and (Get-Location).Path -eq $previousLocation) 'Environment restored after build failure'
        Assert (@(Get-ChildItem -LiteralPath (Join-Path $isolatedRepo 'artifacts\test-temp') -Directory).Count -eq 0) 'Temporary directory cleaned after build failure'
        Set-Content -LiteralPath (Join-Path $scripts 'fail-initialization') -Value ''
        function dotnet { throw 'Build must not run after initialization failure.' }
        Assert-Failure { & (Join-Path $scripts 'Test-Application.ps1') } '*Fixture initialization failed*'
        Assert ($env:TEMP -eq $previousTemp -and $env:TMP -eq $previousTmp -and (Get-Location).Path -eq $previousLocation) 'Environment unchanged after initialization failure'
    }
    finally {
        Remove-Item Function:dotnet
        $env:WORDLENS_RUNNER_FIXTURE_FAIL = $previousFixtureFail
    }
    Write-Host 'Application test process checks passed.'
}
finally {
    $resolved = [IO.Path]::GetFullPath($testRoot)
    $boundary = [IO.Path]::GetFullPath((Join-Path $repo 'artifacts')) + [IO.Path]::DirectorySeparatorChar
    if (-not $resolved.StartsWith($boundary, [StringComparison]::OrdinalIgnoreCase)) { throw 'Fixture directory escapes artifacts.' }
    Remove-Item -LiteralPath $resolved -Recurse -Force
}
