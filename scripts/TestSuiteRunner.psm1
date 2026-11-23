#Requires -Version 7.0
function Invoke-WordLensTestSuites {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable[]]$Suites,
        [switch]$NonInteractive
    )

    $pwsh = Join-Path $PSHOME 'pwsh.exe'
    $hostArguments = @('-NoProfile')
    if ($NonInteractive) { $hostArguments += '-NonInteractive' }
    $totalTimer = [Diagnostics.Stopwatch]::StartNew()
    try {
        foreach ($suite in $Suites) {
            Write-Host "Running $($suite.Script) $($suite.Arguments -join ' ')"
            $scriptPath = Join-Path $PSScriptRoot $suite.Script
            $suiteArguments = $suite.Arguments
            $suiteTimer = [Diagnostics.Stopwatch]::StartNew()
            try {
                # Isolate module mocks, functions and native exit codes between suites.
                & $pwsh @hostArguments -File $scriptPath @suiteArguments
                if ($LASTEXITCODE -ne 0) {
                    throw "$($suite.Script) failed with exit code $LASTEXITCODE."
                }
            } finally {
                Write-Host ("{0} elapsed {1:F2}s." -f $suite.Script, $suiteTimer.Elapsed.TotalSeconds)
            }
        }
    } finally {
        Write-Host ("Total test time {0:F2}s." -f $totalTimer.Elapsed.TotalSeconds)
    }
}

Export-ModuleMember -Function Invoke-WordLensTestSuites
