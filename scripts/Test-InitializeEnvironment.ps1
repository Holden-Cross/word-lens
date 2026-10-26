#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
$previousExitCode = $global:LASTEXITCODE
$previousOutputEncoding = [Console]::OutputEncoding
$repo = Split-Path $PSScriptRoot -Parent
$testRoot = Join-Path $repo ('artifacts/initialization-tests-' + [guid]::NewGuid().ToString('N'))
function Assert($condition, $message) { if (!$condition) { throw $message }; Write-Host "PASS $message" }
function Assert-Failure([scriptblock]$Action, [string]$Pattern) {
    $message = ''
    try { & $Action } catch { $message = $_.Exception.Message }
    Assert ($message -like $Pattern) "Expected failure '$Pattern', got '$message'"
}
try {
    $fixtureRepo = Join-Path $testRoot '中文 fixture repo'
    $scripts = Join-Path $fixtureRepo 'scripts'
    $null = New-Item -ItemType Directory -Path $scripts -Force
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Initialize-Environment.ps1') -Destination $scripts
    @'
function Resolve-WordLensSigningCertificate {
    param([string]$CertificateThumbprint)
    if ($CertificateThumbprint -eq 'invalid') { throw 'Fixture invalid certificate.' }
    if (!$CertificateThumbprint) { $CertificateThumbprint = 'A' * 40 }
    Write-Host 'Fixture signing certificate selected.'
    [pscustomobject]@{ Thumbprint = $CertificateThumbprint }
}
Export-ModuleMember -Function Resolve-WordLensSigningCertificate
'@ | Set-Content -LiteralPath (Join-Path $scripts 'SigningCertificate.psm1') -Encoding utf8
    @'
function Resolve-WordLensVisualStudio {
    [pscustomobject]@{
        InstallationPath = $PSScriptRoot
        MSBuildPath = Join-Path $PSScriptRoot 'MSBuild.ps1'
        OfficeTargetsPath = Join-Path $PSScriptRoot 'OfficeTools/Microsoft.VisualStudio.Tools.Office.targets'
    }
}
function Resolve-WordLensOfficePia {
    param([string[]]$VisualStudioRoots)
    if ($VisualStudioRoots.Count -ne 1 -or $VisualStudioRoots[0] -ne $PSScriptRoot) { throw 'Wrong Visual Studio roots.' }
    [pscustomobject]@{ WordPiaPath = 'fixture Word PIA'; OfficePiaPath = 'fixture Office PIA' }
}
function Write-WordLensOfficeProps {
    param($Pia, $Repository)
    $Pia | Export-Clixml -LiteralPath (Join-Path $Repository 'artifacts/Office-input.xml')
}
Export-ModuleMember -Function Resolve-WordLensVisualStudio, Resolve-WordLensOfficePia, Write-WordLensOfficeProps
'@ | Set-Content -LiteralPath (Join-Path $scripts 'OfficePia.psm1') -Encoding utf8
    @'
$args | Export-Clixml -LiteralPath (Join-Path $PSScriptRoot 'restore-arguments.xml')
if ([Console]::OutputEncoding.CodePage -ne 65001 -or [Console]::OutputEncoding.GetPreamble().Length -ne 0) {
    throw 'MSBuild must run with UTF-8 console output encoding without BOM.'
}
Write-Output 'Fixture MSBuild log: must not become a return value.'
if (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'restore-throw')) { throw 'Fixture MSBuild exception.' }
$global:LASTEXITCODE = [int](Get-Content -LiteralPath (Join-Path $PSScriptRoot 'restore-exit.txt'))
'@ | Set-Content -LiteralPath (Join-Path $scripts 'MSBuild.ps1') -Encoding utf8
    Set-Content -LiteralPath (Join-Path $scripts 'restore-exit.txt') -Value 0
    $initializer = Join-Path $scripts 'Initialize-Environment.ps1'
    $previousLocation = (Get-Location).Path
    Push-Location $testRoot
    try {
        [Console]::OutputEncoding = [System.Text.Encoding]::GetEncoding(936)
        $result = @(& $initializer)
        Assert ([Console]::OutputEncoding.CodePage -eq 936) 'Successful initialization restores legacy console output encoding'
        Assert ($result.Count -eq 1 -and $result[0].Certificate.Thumbprint -eq ('A' * 40)) 'Default initialization returns one context without log pollution'
        Assert ($result[0].VisualStudio.MSBuildPath -eq (Join-Path $scripts 'MSBuild.ps1')) 'Context contains the selected Visual Studio'
        Assert ((Get-Location).Path -eq $testRoot) 'Calling from another directory preserves caller location'
        $restore = @(Import-Clixml -LiteralPath (Join-Path $scripts 'restore-arguments.xml'))
        Assert ($restore[0] -eq (Join-Path $fixtureRepo 'WordLens.sln') -and $restore -contains '/t:Restore' -and $restore -contains '/p:Configuration=Debug') 'Restores the absolute solution path in Debug by default'
        Assert ($restore -contains "/p:VSToolsPath=$scripts") 'Restore uses selected VSTO targets'
        [xml]$signing = Get-Content -LiteralPath (Join-Path $fixtureRepo 'artifacts/WordLens.Signing.props')
        Assert ($signing.Project.PropertyGroup.ManifestCertificateThumbprint -eq ('A' * 40)) 'Writes selected signing identity'
        $pia = Import-Clixml -LiteralPath (Join-Path $fixtureRepo 'artifacts/Office-input.xml')
        Assert ($pia.WordPiaPath -eq 'fixture Word PIA' -and $pia.OfficePiaPath -eq 'fixture Office PIA') 'Delegates Office configuration with resolved PIAs and repository'
        $result = @(& $initializer -Configuration Release -CertificateThumbprint ('B' * 40))
        Assert ([Console]::OutputEncoding.CodePage -eq 936) 'Repeated initialization restores legacy console output encoding'
        $restore = @(Import-Clixml -LiteralPath (Join-Path $scripts 'restore-arguments.xml'))
        [xml]$signing = Get-Content -LiteralPath (Join-Path $fixtureRepo 'artifacts/WordLens.Signing.props')
        Assert ($restore -contains '/p:Configuration=Release' -and $result.Count -eq 1 -and $result[0].Certificate.Thumbprint -eq ('B' * 40) -and $signing.Project.PropertyGroup.ManifestCertificateThumbprint -eq ('B' * 40)) 'Release initialization forwards and persists the specified certificate'
        Set-Content -LiteralPath (Join-Path $scripts 'restore-exit.txt') -Value 7
        $failureOutput = [Collections.Generic.List[object]]::new()
        Assert-Failure { & $initializer | ForEach-Object { $failureOutput.Add($_) } } '*Package restore failed with exit code 7*'
        Assert ([Console]::OutputEncoding.CodePage -eq 936) 'Nonzero restore exit restores legacy console output encoding'
        Assert ($failureOutput.Count -eq 0) 'Failed restore emits no usable context'
        Set-Content -LiteralPath (Join-Path $scripts 'restore-throw') -Value ''
        Assert-Failure { & $initializer | ForEach-Object { $failureOutput.Add($_) } } '*Fixture MSBuild exception*'
        Assert ([Console]::OutputEncoding.CodePage -eq 936) 'MSBuild exception restores legacy console output encoding'
        Assert ($failureOutput.Count -eq 0) 'MSBuild exception emits no usable context'
        [Console]::OutputEncoding = $previousOutputEncoding
        Remove-Item -LiteralPath (Join-Path $scripts 'restore-arguments.xml')
        Assert-Failure { & $initializer -CertificateThumbprint invalid } '*Fixture invalid certificate*'
        Assert-Failure { & $initializer -Configuration invalid } '*Configuration*'
        Assert (!(Test-Path -LiteralPath (Join-Path $scripts 'restore-arguments.xml'))) 'Invalid certificate or configuration prevents restore'
    } finally { Pop-Location }
    Assert ((Get-Location).Path -eq $previousLocation) 'Test restores caller location'
    Write-Host 'Environment initialization checks passed.'
} finally {
    [Console]::OutputEncoding = $previousOutputEncoding
    $global:LASTEXITCODE = $previousExitCode
    Remove-Module SigningCertificate, OfficePia -ErrorAction SilentlyContinue
    $resolved = [IO.Path]::GetFullPath($testRoot)
    $boundary = [IO.Path]::GetFullPath((Join-Path $repo 'artifacts')) + [IO.Path]::DirectorySeparatorChar
    if (!$resolved.StartsWith($boundary, [StringComparison]::OrdinalIgnoreCase)) { throw 'Fixture directory escapes artifacts.' }
    if (Test-Path -LiteralPath $resolved) { Remove-Item -LiteralPath $resolved -Recurse -Force }
}
