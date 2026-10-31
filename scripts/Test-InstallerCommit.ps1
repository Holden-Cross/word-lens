#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'InstallerCommit.psm1') -Force
$repo = Split-Path $PSScriptRoot -Parent
$testRoot = Join-Path $repo ('artifacts/test-temp/commit-' + [guid]::NewGuid().ToString('N'))
$previousExitCode = $global:LASTEXITCODE
function Assert($condition, $message) { if (!$condition) { throw $message }; Write-Host "PASS $message" }
function Invoke-GitFixture {
    & git @args | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "Fixture Git failed: $args" }
}
try {
    $null = New-Item -ItemType Directory -Path $testRoot -Force
    $source = Join-Path $testRoot '中文 source & repo'
    Invoke-GitFixture init --quiet $source
    Assert ((Get-WordLensInstallerCommit $source) -ceq '') 'Repository without HEAD omits commit'
    Invoke-GitFixture -C $source -c user.name=Fixture -c user.email=fixture@example.invalid -c commit.gpgsign=false commit --quiet --allow-empty -m fixture
    $expected = & git -C $source rev-parse HEAD
    Assert ((Get-WordLensInstallerCommit $source) -ceq $expected) 'Reads complete HEAD from repository with special path characters'
    $archive = Join-Path $source 'archive'
    $null = New-Item -ItemType Directory -Path $archive
    Assert ((Get-WordLensInstallerCommit $archive) -ceq '') 'Source archive does not inherit parent repository HEAD'
    $worktree = Join-Path $testRoot 'worktree'
    Invoke-GitFixture -C $source worktree add --quiet --detach $worktree HEAD
    Assert ((Test-Path -LiteralPath (Join-Path $worktree '.git') -PathType Leaf) -and
        (Get-WordLensInstallerCommit $worktree) -ceq $expected) 'Supports worktree .git files'
    $broken = Join-Path $testRoot 'broken'
    $null = New-Item -ItemType Directory -Path $broken
    Set-Content -LiteralPath (Join-Path $broken '.git') -Value 'gitdir: missing'
    Assert ((Get-WordLensInstallerCommit $broken) -ceq '') 'Git command failure omits commit'

    $module = Get-Module InstallerCommit
    & $module { function script:Get-Command { throw 'Git unavailable' } }
    Assert ((Get-WordLensInstallerCommit $source) -ceq '') 'Missing Git omits commit'
    $fakeGit = Join-Path $testRoot 'fake-git.ps1'
    & $module {
        param($path)
        $script:fakeGit = $path
        function script:Get-Command { [pscustomobject]@{ Source = $script:fakeGit } }
    } $fakeGit
    foreach ($output in @('not-a-commit', ('a' * 39), (('a' * 40) + "`n" + ('b' * 40)))) {
        @('param([Parameter(ValueFromRemainingArguments)]$Arguments)', '$global:LASTEXITCODE = 0', "@'", $output, "'@") |
            Set-Content -LiteralPath $fakeGit
        Assert ((Get-WordLensInstallerCommit $source) -ceq '') 'Invalid Git output omits commit'
    }
} finally {
    Remove-Module InstallerCommit -ErrorAction SilentlyContinue
    $global:LASTEXITCODE = $previousExitCode
    $resolvedRoot = [IO.Path]::GetFullPath((Join-Path $repo 'artifacts/test-temp')) + [IO.Path]::DirectorySeparatorChar
    $resolvedTest = [IO.Path]::GetFullPath($testRoot)
    if (!$resolvedTest.StartsWith($resolvedRoot, [StringComparison]::OrdinalIgnoreCase)) { throw 'Test directory escapes workspace test root.' }
    if (Test-Path -LiteralPath $resolvedTest) { Remove-Item -LiteralPath $resolvedTest -Recurse -Force }
}
