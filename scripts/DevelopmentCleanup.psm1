#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'SigningCertificate.psm1') -Force

function Unregister-WordLensDevelopmentAddIn {
    & (Join-Path $PSScriptRoot 'Unregister-AddIn.ps1') -CleanCertificate:$false -Confirm:$false -WhatIf:$false
}

function Assert-WordLensCleanupPath {
    param([string]$Path, [string]$Root, [switch]$Recurse)
    $full = [IO.Path]::GetFullPath($Path)
    $boundary = [IO.Path]::GetFullPath($Root).TrimEnd('\', '/') + [IO.Path]::DirectorySeparatorChar
    if (-not $full.StartsWith($boundary, [StringComparison]::OrdinalIgnoreCase)) {
        throw "Cleanup target is outside its allowed root: $full"
    }
    # Check ancestors too: a normal-looking child can live beneath a junction.
    $cursor = $full
    while ($cursor) {
        if (Test-Path -LiteralPath $cursor) {
            $item = Get-Item -LiteralPath $cursor -Force
            if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) {
                throw "Cleanup refuses a symbolic link or junction: $cursor"
            }
        }
        $cursor = Split-Path $cursor -Parent
    }
    if ($Recurse -and (Test-Path -LiteralPath $full)) {
        # Walk one level at a time, refusing links before descending into them.
        $pending = [Collections.Generic.Stack[string]]::new()
        $pending.Push($full)
        while ($pending.Count) {
            foreach ($child in Get-ChildItem -LiteralPath $pending.Pop() -Force) {
                if ($child.Attributes -band [IO.FileAttributes]::ReparsePoint) {
                    throw "Cleanup refuses a symbolic link or junction: $($child.FullName)"
                }
                if ($child.PSIsContainer) { $pending.Push($child.FullName) }
            }
        }
    }
}

function Invoke-WordLensDevelopmentCleanup {
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [Parameter(Mandatory)][string]$Repository,
        [Parameter(Mandatory)][string]$TemporaryDirectory,
        [Parameter(Mandatory)][string]$LocalApplicationData
    )
    $running = @(Get-Process -Name WINWORD, WordLens.Tests -ErrorAction SilentlyContinue)
    if ($running.Count -and -not $WhatIfPreference) {
        throw "Close Word and WordLens.Tests before cleanup. Running PIDs: $($running.Id -join ', ')"
    }
    $failures = [Collections.Generic.List[string]]::new()
    $targets = [Collections.Generic.List[object]]::new()
    $registration = 'HKCU:\Software\Microsoft\Office\Word\Addins\WordLens.AddIn'
    try {
        if ((Test-Path -LiteralPath $registration) -and $PSCmdlet.ShouldProcess($registration, 'Unregister WordLens add-in')) {
            Unregister-WordLensDevelopmentAddIn
        }
    } catch { $failures.Add("Registration: $($_.Exception.Message)") }

    try {
        foreach ($certificate in Get-ChildItem -LiteralPath 'Cert:\CurrentUser\My') {
            if (!(Test-WordLensCertificateIdentity $certificate)) { continue }
            $path = 'Cert:\CurrentUser\My\' + $certificate.Thumbprint
            try {
                if ($PSCmdlet.ShouldProcess($path, 'Remove WordLens development certificate')) {
                    Remove-Item -LiteralPath $path -DeleteKey -Force -WhatIf:$false -Confirm:$false
                    Write-Output "Removed certificate: $path"
                }
            } catch { $failures.Add("${path}: $($_.Exception.Message)") }
        }
    } catch { $failures.Add("Certificate discovery: $($_.Exception.Message)") }

    foreach ($project in 'src/WordLens.Core', 'src/WordLens.Viewer', 'src/WordLens.Word', 'src/WordLens.AddIn', 'tests/WordLens.Tests') {
        foreach ($directory in 'bin', 'obj') {
            $targets.Add(@{ Path = Join-Path $Repository "$project/$directory"; Root = $Repository; Directory = $true })
        }
    }
    $artifacts = Join-Path $Repository 'artifacts'
    foreach ($name in 'WordLens.Office.props', 'WordLens.Signing.props', 'test-temp') {
        $targets.Add(@{ Path = Join-Path $artifacts $name; Root = $Repository; Directory = ($name -eq 'test-temp') })
    }
    $targets.Add(@{ Path = Join-Path $LocalApplicationData 'WordLens/debug.log'; Root = $LocalApplicationData; Directory = $false })
    $guid = '[0-9a-fA-F]{32}'
    foreach ($location in @(@{ Path = $artifacts; Root = $Repository; Kind = 'artifacts' },
                            @{ Path = $TemporaryDirectory; Root = $TemporaryDirectory; Kind = 'temp' })) {
        try {
            # Validate the discovery directory without requiring it to be a child of itself.
            Assert-WordLensCleanupPath -Path (Join-Path $location.Path '__cleanup_boundary_check__') -Root $location.Root
            if (-not (Test-Path -LiteralPath $location.Path)) { continue }
            foreach ($item in Get-ChildItem -LiteralPath $location.Path -Force) {
                $match = if ($location.Kind -eq 'artifacts') {
                    ($item.PSIsContainer -and $item.Name -cmatch "^pia-tests-$guid$") -or
                    (-not $item.PSIsContainer -and $item.Extension -ieq '.log')
                } elseif ($item.PSIsContainer) {
                    $item.Name -cmatch "^WordLens(Crop|Export|Probe|Index)-$guid$"
                } else {
                    $item.Name -cmatch "^WordLens-(acceptance|resolution)-$guid\.png$" -or
                    $item.Name -cmatch "^(WordLensIndex-|WordLens-VSTO-index-)$guid\.docx$"
                }
                if ($match) { $targets.Add(@{ Path = $item.FullName; Root = $location.Root; Directory = $item.PSIsContainer }) }
            }
        } catch { $failures.Add("Discovery at $($location.Path): $($_.Exception.Message)") }
    }
    foreach ($target in $targets) {
        try {
            Assert-WordLensCleanupPath -Path $target.Path -Root $target.Root -Recurse:$target.Directory
            if (-not (Test-Path -LiteralPath $target.Path)) { continue }
            $item = Get-Item -LiteralPath $target.Path -Force
            if ([bool]$item.PSIsContainer -ne $target.Directory) { throw 'Unexpected target type.' }
            if ($PSCmdlet.ShouldProcess($target.Path, 'Remove development artifact')) {
                Remove-Item -LiteralPath $target.Path -Recurse:$target.Directory -Force -WhatIf:$false -Confirm:$false
                Write-Output "Removed: $($target.Path)"
            }
        } catch { $failures.Add("$($target.Path): $($_.Exception.Message)") }
    }
    if ($failures.Count) { throw "Cleanup had $($failures.Count) failure(s):`n$($failures -join "`n")" }
    Write-Output 'WordLens development cleanup complete (or previewed). Missing targets were skipped.'
}

Export-ModuleMember -Function Invoke-WordLensDevelopmentCleanup
