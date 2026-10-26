$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'OfficePia.psm1') -Force
$repo = Split-Path $PSScriptRoot -Parent
$actual = Resolve-WordLensOfficePia
$testRoot = Join-Path $repo ('artifacts/pia-tests-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $testRoot
$count = 0
function Assert-Pia($condition, $message) {
    if (-not $condition) { throw $message }
    $script:count++
}
function Copy-PiaPair($destination) {
    $null = New-Item -ItemType Directory -Path $destination -Force
    Copy-Item -LiteralPath $actual.WordPiaPath -Destination (Join-Path $destination 'Microsoft.Office.Interop.Word.dll')
    Copy-Item -LiteralPath $actual.OfficePiaPath -Destination (Join-Path $destination 'Office.dll')
}
try {
    $module = Get-Module OfficePia
    foreach ($name in @('Microsoft.Office.Interop.Word', 'office')) {
        foreach ($version in @('15.0.0.0', '15.2.3.4')) {
            $identityText = "$name, Version=$version, PublicKeyToken=71e9bce111e9429c"
            $accepted = & $module { param($text) Test-WordLensPiaIdentity ([Reflection.AssemblyName]::new($text)) } $identityText
            Assert-Pia $accepted "Major version 15 rejected: $identityText"
        }
    }
    foreach ($identityText in @(
        'Microsoft.Office.Interop.Word, Version=14.0.0.0, PublicKeyToken=71e9bce111e9429c',
        'Microsoft.Office.Interop.Word, Version=16.0.0.0, PublicKeyToken=71e9bce111e9429c',
        'Microsoft.Office.Interop.Word, Version=15.0.0.0, PublicKeyToken=0000000000000000',
        'Microsoft.Office.Interop.Word, Version=15.0.0.0',
        'Unexpected, Version=15.0.0.0, PublicKeyToken=71e9bce111e9429c'
    )) {
        $accepted = & $module { param($text) Test-WordLensPiaIdentity ([Reflection.AssemblyName]::new($text)) } $identityText
        Assert-Pia (-not $accepted) "Unexpected identity accepted: $identityText"
    }
    $vs = Join-Path $testRoot 'Visual Studio & local'
    $shared = Join-Path $testRoot 'Shared'
    $gac = Join-Path $testRoot 'GAC'
    Copy-PiaPair (Join-Path $vs 'B/Office15')
    Copy-PiaPair (Join-Path $vs 'A/Office15')
    Copy-PiaPair $shared
    foreach ($source in @($actual.WordPiaPath, $actual.OfficePiaPath)) {
        $identity = [Reflection.AssemblyName]::GetAssemblyName($source)
        $destination = Join-Path $gac "$($identity.Name)/$($identity.Version)__71e9bce111e9429c"
        $null = New-Item -ItemType Directory -Path $destination -Force
        Copy-Item -LiteralPath $source -Destination (Join-Path $destination ([IO.Path]::GetFileName($source)))
    }
    $resolved = Resolve-WordLensOfficePia -VisualStudioRoots @($vs) -SharedRoots @($shared) -GacRoots @($gac)
    Assert-Pia ($resolved.WordPiaPath -eq (Join-Path $vs 'A/Office15/Microsoft.Office.Interop.Word.dll')) 'VS priority / candidate order failed.'
    Assert-Pia ($resolved.OfficePiaPath -eq (Join-Path $vs 'A/Office15/Office.dll')) 'Office candidate order failed.'
    $resolved = Resolve-WordLensOfficePia -VisualStudioRoots @() -SharedRoots @($shared) -GacRoots @($gac)
    Assert-Pia ($resolved.WordPiaPath.StartsWith($shared)) 'Shared priority failed.'
    $resolved = Resolve-WordLensOfficePia -VisualStudioRoots @() -SharedRoots @() -GacRoots @($gac)
    Assert-Pia ($resolved.WordPiaPath.StartsWith($gac)) 'GAC fallback failed.'
    $resolved = Resolve-WordLensOfficePia -VisualStudioRoots @() -SharedRoots @() -GacRoots @((Join-Path $testRoot 'missing-old-GAC'), $gac)
    Assert-Pia ($resolved.WordPiaPath.StartsWith($gac)) 'Second GAC root fallback failed.'
    $invalid = Join-Path $testRoot 'Invalid'
    $null = New-Item -ItemType Directory -Path $invalid
    Copy-Item -LiteralPath ([object].Assembly.Location) -Destination (Join-Path $invalid 'Microsoft.Office.Interop.Word.dll')
    Set-Content -LiteralPath (Join-Path $invalid 'office.dll') -Value 'not an assembly'
    $resolved = Resolve-WordLensOfficePia -VisualStudioRoots @($invalid) -SharedRoots @() -GacRoots @($gac)
    Assert-Pia ($resolved.WordPiaPath.StartsWith($gac)) 'Invalid identity was accepted.'
    $failed = $false
    try { Resolve-WordLensOfficePia -VisualStudioRoots @($invalid) -SharedRoots @() -GacRoots @() }
    catch { $failed = $_.Exception.Message -like '*Office PIA not found*' }
    Assert-Pia $failed 'Missing PIA should fail clearly.'
    $special = Join-Path $testRoot 'special & path'
    $specialPia = [pscustomobject]@{ WordPiaPath = 'C:\path & space\$(test);%\Word.dll'; OfficePiaPath = 'C:\Office & DLL\Office.dll' }
    Write-WordLensOfficeProps -Pia $specialPia -Repository $special
    $xml = [xml](Get-Content -LiteralPath (Join-Path $special 'artifacts/WordLens.Office.props') -Raw)
    Assert-Pia ($xml.Project.PropertyGroup.WordPiaPath -eq 'C:\path & space\%24%28test%29%3B%25\Word.dll') 'XML/MSBuild escaping failed.'
    Write-WordLensOfficeProps -Pia $actual -Repository $special
    $xml = [xml](Get-Content -LiteralPath (Join-Path $special 'artifacts/WordLens.Office.props') -Raw)
    Assert-Pia ([Uri]::UnescapeDataString($xml.Project.PropertyGroup.WordPiaPath) -eq $actual.WordPiaPath) 'Configuration refresh failed.'
    Write-Host "$count PIA checks passed."
} finally {
    $resolvedRoot = [IO.Path]::GetFullPath($testRoot)
    $boundary = [IO.Path]::GetFullPath((Join-Path $repo 'artifacts')) + [IO.Path]::DirectorySeparatorChar
    if (-not $resolvedRoot.StartsWith($boundary, [StringComparison]::OrdinalIgnoreCase)) { throw 'Unsafe test cleanup path.' }
    Remove-Item -LiteralPath $resolvedRoot -Recurse -Force
}
