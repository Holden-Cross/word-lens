$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'OfficePia.psm1') -Force
$failures = [Collections.Generic.List[string]]::new()
$installations = @(Get-WordLensVisualStudio)
$officeTools = $null
try { $officeTools = Resolve-WordLensVisualStudio -Installations $installations }
catch { $failures.Add($_.Exception.Message) }
$wordPath = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE' -ErrorAction SilentlyContinue
$wordExecutable = if ($wordPath) { $wordPath.'(default)' } else { $null }
$word64 = $false
if ($wordExecutable -and (Test-Path -LiteralPath $wordExecutable)) {
    # Read the PE machine type, including MSI installations without ClickToRun metadata.
    $stream = [IO.File]::OpenRead($wordExecutable)
    $reader = [IO.BinaryReader]::new($stream)
    try {
        $stream.Position = 0x3c
        $header = $reader.ReadInt32()
        $stream.Position = $header
        $word64 = $reader.ReadUInt32() -eq 0x00004550 -and $reader.ReadUInt16() -eq 0x8664
    } finally { $reader.Dispose() }
}
$checks = [ordered]@{
    PowerShell7 = $PSVersionTable.PSVersion.Major -ge 7
    Windows11X64 = [Environment]::Is64BitOperatingSystem -and [Environment]::OSVersion.Version.Build -ge 22000
    WordX64 = $word64
    VisualStudioOfficeTools = $null -ne $officeTools
    Net48TargetingPack = Test-Path -LiteralPath (Join-Path ${env:ProgramFiles(x86)} 'Reference Assemblies/Microsoft/Framework/.NETFramework/v4.8/mscorlib.dll')
    VstoRuntime = (Test-Path -LiteralPath (Join-Path ${env:ProgramFiles(x86)} 'Common Files/Microsoft Shared/VSTO/10.0')) -or
        (Test-Path -LiteralPath (Join-Path $env:ProgramFiles 'Common Files/Microsoft Shared/VSTO/10.0'))
}
try {
    $piaRoots = if ($officeTools) { @($officeTools.InstallationPath) } else { @() }
    $pia = Resolve-WordLensOfficePia -VisualStudioRoots $piaRoots
    $pia | Format-List
} catch { $failures.Add($_.Exception.Message) }
$sdkCommand = Get-Command dotnet -ErrorAction SilentlyContinue
$sdks = if ($sdkCommand) { @(& $sdkCommand.Source --list-sdks); $sdkExit = $LASTEXITCODE } else { @() }
$checks['NetSdk'] = $sdkCommand -and $sdkExit -eq 0 -and $sdks.Count -gt 0
foreach ($name in $checks.Keys) {
    if (-not $checks[$name]) { $failures.Add("Missing or unsupported dependency: $name") }
}
[pscustomobject]$checks | Format-List
$sdks
if ($failures.Count -gt 0) {
    foreach ($failure in $failures) { Write-Host $failure -ForegroundColor Red }
    exit 1
}
Write-Host 'Environment checks passed.'
