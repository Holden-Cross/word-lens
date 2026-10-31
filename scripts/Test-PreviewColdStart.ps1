#Requires -Version 7.0
[CmdletBinding()]
param(
    [ValidateRange(1, 20)][int]$Samples = 5,
    [string]$OutputDirectory,
    [ValidateRange(10, 60)][int]$TimeoutSeconds = 55,
    [ValidateRange(0, 3)][int]$FixtureRetryCount = 2,
    [switch]$Resume
)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
$runner = Join-Path $repo 'tests/WordLens.Tests/bin/Debug/net48/WordLens.Tests.exe'
if (!(Test-Path -LiteralPath $runner)) { throw 'Build WordLens.Tests before running the cold-start benchmark.' }
if (@(Get-Process -Name WINWORD -ErrorAction SilentlyContinue).Count -gt 0) {
    throw 'Close Word before running isolated cold-start samples.'
}
if (!$OutputDirectory) { $OutputDirectory = Join-Path $repo 'artifacts/warmup-cold' }
$output = [IO.Path]::GetFullPath($OutputDirectory)
$null = New-Item -ItemType Directory -Force -Path $output
$temporary = Join-Path $output 'temp'
$null = New-Item -ItemType Directory -Force -Path $temporary
$results = [Collections.Generic.List[object]]::new()
$metadataPath = Join-Path $output 'run-info.json'
$samplePath = Join-Path $output 'samples.json'
$runnerRoot = Split-Path $runner -Parent
$signatures = Get-ChildItem -LiteralPath $runnerRoot -Recurse -File |
    Where-Object { $_.Extension -in @('.exe', '.dll', '.config') } |
    Sort-Object FullName | ForEach-Object {
        $_.FullName.Substring($runnerRoot.Length) + '=' + (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash
    }
$hasher = [Security.Cryptography.SHA256]::Create()
try { $runnerHash = [BitConverter]::ToString($hasher.ComputeHash([Text.Encoding]::UTF8.GetBytes(($signatures -join "`n")))).Replace('-', '') }
finally { $hasher.Dispose() }
if ($Resume) {
    if (!(Test-Path -LiteralPath $metadataPath)) { throw 'Resume requires run-info.json from the same test build.' }
    $metadata = Get-Content -LiteralPath $metadataPath -Raw | ConvertFrom-Json
    if ($metadata.RunnerHash -ne $runnerHash -or $metadata.Samples -ne $Samples) { throw 'Cannot resume with different test binaries or sample count.' }
    if (Test-Path -LiteralPath $samplePath) {
        foreach ($saved in @(Get-Content -LiteralPath $samplePath -Raw | ConvertFrom-Json)) { $results.Add($saved) }
    }
} else {
    if (Test-Path -LiteralPath $samplePath) { throw 'Output already contains samples; use a new directory or -Resume.' }
    @{ RunnerHash = $runnerHash; Samples = $Samples } | ConvertTo-Json | Set-Content -LiteralPath $metadataPath -Encoding utf8
}
$modes = @('baseline', 'ready', 'immediate')
foreach ($scenario in @('ordinary', 'large', 'paragraph')) {
    for ($sample = 0; $sample -lt $Samples; $sample++) {
        for ($offset = 0; $offset -lt $modes.Count; $offset++) {
            $mode = $modes[($sample + $offset) % $modes.Count]
            $name = "$scenario-$sample-$mode"
            if (@($results | Where-Object { $_.Sample -eq $sample -and $_.Mode -eq $mode -and $_.Scenario -eq $scenario }).Count -gt 0) { continue }
            for ($attempt = 0; $attempt -le $FixtureRetryCount; $attempt++) {
                $info = [Diagnostics.ProcessStartInfo]::new($runner)
                $info.UseShellExecute = $false
                $info.CreateNoWindow = $true
                $info.WorkingDirectory = $repo
                $info.RedirectStandardOutput = $true
                $info.RedirectStandardError = $true
                $info.Environment['TEMP'] = $temporary
                $info.Environment['TMP'] = $temporary
                foreach ($argument in @('--preview-cold-sample', $mode, $scenario)) { $info.ArgumentList.Add($argument) }
                $process = [Diagnostics.Process]::Start($info)
                try {
                    $stdout = $process.StandardOutput.ReadToEndAsync()
                    $stderr = $process.StandardError.ReadToEndAsync()
                    if (!$process.WaitForExit($TimeoutSeconds * 1000)) {
                        $process.Kill()
                        $null = $process.WaitForExit(5000)
                        throw "$name timed out. Check the test Word instance before retrying."
                    }
                    $text = $stdout.GetAwaiter().GetResult()
                    $errorText = $stderr.GetAwaiter().GetResult()
                    $logName = "$name-attempt-$attempt-$([DateTime]::UtcNow.Ticks).log"
                    [IO.File]::WriteAllText((Join-Path $output $logName), $text + $errorText)
                    if ($process.ExitCode -ne 0) {
                        $invalidHit = ($text + $errorText) -match 'System.Exception: Cold double-click accepted'
                        if ($invalidHit -and $attempt -lt $FixtureRetryCount -and @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue).Count -eq 0) {
                            Write-Warning "Invalid synthetic hit in $logName; preserving log and retrying in a fresh process."
                            continue
                        }
                        throw "$name failed; see $logName. No further samples started."
                    }
                    $line = @($text -split '\r?\n' | Where-Object { $_.StartsWith('ColdSummary ') })
                    if ($line.Count -ne 1) { throw "$name did not produce exactly one summary." }
                    $row = [ordered]@{ Sample = $sample; Attempt = $attempt; Log = $logName }
                    foreach ($match in [regex]::Matches($line[0], '(\w+)=([^ ]+)')) {
                        $key = $match.Groups[1].Value
                        $value = $match.Groups[2].Value
                        if ($key -match '(Ms|MiB|Pid)$') { $row[$key] = [double]::Parse($value, [Globalization.CultureInfo]::InvariantCulture) }
                        else { $row[$key] = $value }
                    }
                    $results.Add([pscustomobject]$row)
                    ConvertTo-Json -InputObject @($results.ToArray()) -Depth 3 | Set-Content -LiteralPath $samplePath -Encoding utf8
                    Write-Output "$name FirstWindowMs=$($row.FirstWindowMs) RepeatWindowMs=$($row.RepeatWindowMs) Warmup=$($row.Status)"
                    break
                }
                finally { $process.Dispose() }
            }
        }
    }
}
function Get-ColdStatistic([object[]]$Rows, [string]$Metric) {
    $ordered = @($Rows.$Metric | Sort-Object)
    $count = $ordered.Count
    $median = if ($count % 2) { $ordered[[int][Math]::Floor($count / 2)] } else { ($ordered[$count / 2 - 1] + $ordered[$count / 2]) / 2 }
    [pscustomobject]@{ Median = $median; P95 = $ordered[[int][Math]::Ceiling($count * 0.95) - 1] }
}
$summary = foreach ($group in ($results | Group-Object Scenario, Mode)) {
    $row = [ordered]@{ Scenario = $group.Group[0].Scenario; Mode = $group.Group[0].Mode; Samples = $group.Count }
    foreach ($metric in @('ConstructorMs', 'LeadMs', 'WarmupMs', 'FirstWindowMs', 'FirstImageMs', 'RepeatWindowMs', 'RepeatImageMs', 'ClickPrivateDeltaMiB', 'SettledPrivateDeltaMiB')) {
        $statistic = Get-ColdStatistic $group.Group $metric
        $row[$metric + 'Median'] = $statistic.Median
        $row[$metric + 'P95'] = $statistic.P95
    }
    [pscustomobject]$row
}
$summary | Export-Csv -LiteralPath (Join-Path $output 'summary.csv') -NoTypeInformation -Encoding utf8
$summary | Format-Table Scenario, Mode, Samples, FirstWindowMsMedian, FirstWindowMsP95, RepeatWindowMsMedian
