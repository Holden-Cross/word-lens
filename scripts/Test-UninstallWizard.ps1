#Requires -Version 7.0
[CmdletBinding()]
param(
    [switch]$Preview,
    [switch]$KeepArtifacts,
    [ValidateSet('control-panel', 'direct')][string]$PreviewEntry = 'control-panel',
    [ValidateSet('en', 'zh')][string]$Language = 'zh',
    [ValidateSet('true', 'false', 'missing')][string]$RuntimeRecord = 'true'
)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
$testRoot = Join-Path $repo 'artifacts/test-temp'
$testId = [guid]::NewGuid().ToString('N')
$testDirectory = Join-Path $testRoot ('uninstall wizard 中文-' + $testId)
Import-Module (Join-Path $PSScriptRoot 'InnoSetup.psm1') -Force
$iscc = Resolve-WordLensRepositoryInnoSetup -Repository $repo
function Invoke-TestProcess([string]$Path, [string[]]$Arguments, [int]$ExpectedExitCode = 0) {
    $uninstallLog = $null
    $direct = $false
    if ([IO.Path]::GetFileName($Path) -eq 'unins000.exe') {
        $direct = '/SILENT' -notin $Arguments -and '/VERYSILENT' -notin $Arguments
        Remove-Item -LiteralPath (Join-Path $testDirectory 'finished.txt') -ErrorAction SilentlyContinue
        $uninstallLog = Join-Path $testDirectory ('uninstall-' + [guid]::NewGuid().ToString('N') + '.log')
        $Arguments += "/LOG=$uninstallLog"
    }
    $info = [Diagnostics.ProcessStartInfo]::new($Path)
    $info.UseShellExecute = $false
    foreach ($argument in $Arguments) { $info.ArgumentList.Add($argument) }
    $process = [Diagnostics.Process]::Start($info)
    try {
        if (!$process.WaitForExit(20000)) { $process.Kill(); throw "Test process timed out: $Path" }
        $launcherExitCode = if ($direct) { 1 } else { $ExpectedExitCode }
        if ($process.ExitCode -ne $launcherExitCode) { throw "Test process failed ($($process.ExitCode)): $Path" }
        if ($direct) {
            $deadline = [DateTime]::UtcNow.AddSeconds(20)
            while (!(Test-Path -LiteralPath (Join-Path $testDirectory 'finished.txt'))) {
                if ([DateTime]::UtcNow -ge $deadline) { throw 'Relaunched uninstall did not finish.' }
                Start-Sleep -Milliseconds 100
            }
        }
        # Inno's launcher exits before the second phase sends its completion message.
        if ($uninstallLog) {
            $deadline = [DateTime]::UtcNow.AddSeconds(5)
            do {
                if ((Test-Path -LiteralPath $uninstallLog) -and
                    (Get-Content -LiteralPath $uninstallLog -Raw).Contains('Log closed.')) { break }
                if ([DateTime]::UtcNow -ge $deadline) { throw 'Uninstaller second phase did not finish.' }
                Start-Sleep -Milliseconds 100
            } while ($true)
        }
    } finally { $process.Dispose() }
}
try {
    $null = New-Item -ItemType Directory -Path $testDirectory -Force
    $identity = Join-Path $testDirectory 'ReleaseIdentity.cs'
    Set-Content -LiteralPath $identity -Value 'namespace WordLens.Setup { internal static class ReleaseIdentity { internal const string PublicKey = "uninstall-test-only"; internal const string Version = "1.0.0"; } }'
    $helper = Join-Path $testDirectory 'WordLens.Setup.exe'
    & (Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe') /nologo /target:exe /platform:x64 "/out:$helper" /r:System.Xml.Linq.dll /r:System.Security.dll `
        (Join-Path $repo 'src/WordLens.Setup/Program.cs') (Join-Path $repo 'src/WordLens.Setup/SetupLogWatcher.cs') `
        (Join-Path $repo 'src/WordLens.Setup/UninstallRelaunch.cs') (Join-Path $repo 'src/WordLens.Core/AppConfiguration.cs') $identity
    if ($LASTEXITCODE -ne 0) { throw 'Uninstall helper compilation failed.' }
    Set-Content -LiteralPath (Join-Path $testDirectory 'marker.txt') -Value 'Disposable test payload'
    $source = Get-Content -LiteralPath (Join-Path $repo 'installer/WordLens.iss') -Raw
    $messages = $source.Substring($source.IndexOf('[CustomMessages]'))
    $messages = $messages.Substring(0, $messages.IndexOf('[Code]'))
    $messagesPath = Join-Path $testDirectory 'Messages.iss'
    Set-Content -LiteralPath $messagesPath -Value $messages -Encoding utf8
    # Execute production events against isolated configuration and mocked helper operations.
    $events = $source.Substring($source.IndexOf('function InitializeUninstall(): Boolean;'))
    $events = $events.Replace('{localappdata}\WordLens\config.ini', '{#Output}\config.ini')
    $wizardPath = Join-Path $repo 'installer/UninstallWizard.iss'
    if (!$Preview) {
        $events = $events.Replace('MsgBox(', 'TestMsgBox(')
        $wizard = (Get-Content -LiteralPath $wizardPath -Raw).Replace('Form.ShowModal', 'TestConfirm(Form)')
        $wizardPath = Join-Path $testDirectory 'Wizard.iss'
        Set-Content -LiteralPath $wizardPath -Value $wizard -Encoding utf8
    }
    $eventsPath = Join-Path $testDirectory 'Events.iss'
    Set-Content -LiteralPath $eventsPath -Value $events -Encoding utf8
    $entry = $source.Substring($source.IndexOf('procedure ConfigureInteractiveUninstallEntry();'))
    $entry = $entry.Substring(0, $entry.IndexOf('function SetupProcessId()'))
    $entryPath = Join-Path $testDirectory 'Entry.iss'
    Set-Content -LiteralPath $entryPath -Value $entry -Encoding utf8
    $registryArguments = @()
    if (!$Preview) { $registryArguments = @('/DTestRegistry') }
    & $iscc @registryArguments /Qp "/DHelper=$helper" "/DOutput=$testDirectory" "/DTestId=$testId" "/DEntryInclude=$entryPath" "/DMessagesInclude=$messagesPath" "/DEventsInclude=$eventsPath" `
        "/DRuntimeInclude=$(Join-Path $repo 'installer/RuntimeUninstall.iss')" `
        "/DWizardInclude=$wizardPath" `
        "/DChineseMessages=$(Join-Path $repo 'installer/ChineseSimplified.isl')" `
        (Join-Path $repo 'tests/WordLens.Setup.Tests/UninstallWizard.iss')
    if ($LASTEXITCODE -ne 0) { throw 'Uninstall wizard harness compilation failed.' }
    $setup = Join-Path $testDirectory 'wizard-tests.exe'
    $uninstaller = Join-Path $testDirectory 'app/unins000.exe'
    $actionsPath = Join-Path $testDirectory 'actions.txt'
    $configPath = Join-Path $testDirectory 'config.ini'
    Set-Content -LiteralPath $configPath -Value "[Installation]`nvsto_runtime_installed_by_wordlens=true"
    foreach ($mode in @('/SILENT', '/VERYSILENT')) {
        $caseDirectory = Join-Path $testDirectory $mode.TrimStart('/')
        Invoke-TestProcess $setup @('/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART', "/LANG=$Language", "/DIR=$caseDirectory")
        if (!$Preview) {
            $entryKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\WordLens-Wizard-Tests-${testId}_is1"
            $entryValues = Get-ItemProperty -LiteralPath $entryKey
            $expectedCommand = '"' + (Join-Path $caseDirectory 'unins000.exe') + '" /LOG /SILENT /WORDLENSINTERACTIVE /NORESTART'
            if ($entryValues.UninstallString -ne $expectedCommand -or $entryValues.QuietUninstallString.Contains('WORDLENSINTERACTIVE')) {
                throw 'Windows uninstall entry lost its path/log arguments or modified the quiet entry.'
            }
            Write-Output 'PASS actual Windows uninstall entry preserves the executable/log and leaves the quiet entry silent'
        }
        Invoke-TestProcess (Join-Path $caseDirectory 'unins000.exe') @($mode, '/SUPPRESSMSGBOXES', '/NORESTART')
        $actions = Get-Content -LiteralPath $actionsPath -Raw
        if ($actions.Trim() -ne "closed`r`nuninstall" -or (Test-Path (Join-Path $caseDirectory 'marker.txt'))) {
            throw "Genuine $mode uninstall did not preserve runtime/user data or finish removing the test payload."
        }
        Remove-Item -LiteralPath $actionsPath
        Write-Output "PASS genuine $mode uninstall skips the confirmation page and preserves VSTO Runtime and user data"
    }
    if (!$Preview) {
      foreach ($entryMode in @('control-panel', 'direct')) {
        foreach ($record in @('true', 'false', 'missing')) {
            foreach ($case in @('default', 'keep-data', 'keep-runtime', 'keep-both', 'cancel', 'failure', 'exception')) {
                # Production uninstall resets runtime ownership; restore the fixture for each case.
                if ($record -eq 'missing') { Remove-Item -LiteralPath $configPath -ErrorAction SilentlyContinue }
                else { Set-Content -LiteralPath $configPath -Value "[Installation]`nvsto_runtime_installed_by_wordlens=$record" }
                Invoke-TestProcess $setup @('/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART', "/LANG=$Language")
                foreach ($name in @('actions.txt', 'messages.txt', 'checks.txt')) {
                    Remove-Item -LiteralPath (Join-Path $testDirectory $name) -ErrorAction SilentlyContinue
                }
                $arguments = @('/SILENT', '/WORDLENSINTERACTIVE', '/NORESTART')
                if ($entryMode -eq 'direct') { $arguments = @() }
                if ($record -ne 'true') { $arguments += '/NORUNTIME' }
                if ($case -in @('keep-data', 'keep-both')) { $arguments += '/KEEPDATA' }
                if ($case -in @('keep-runtime', 'keep-both')) { $arguments += '/KEEPRUNTIME' }
                if ($case -eq 'cancel') { $arguments += '/CANCEL' }
                if ($case -eq 'failure') { $arguments += '/FAILCLEANUP' }
                if ($case -eq 'exception') { $arguments += '/THROWCLEANUP' }
                $expectedExitCode = if ($case -eq 'cancel') { 1 } else { 0 }
                Invoke-TestProcess $uninstaller $arguments $expectedExitCode
                $actual = @(Get-Content -LiteralPath $actionsPath)
                $expected = @('closed')
                if ($case -ne 'cancel') {
                    $expected += 'uninstall'
                    if ($record -eq 'true' -and $case -notin @('keep-runtime', 'keep-both')) { $expected += 'runtime-removed' }
                    if ($case -notin @('keep-data', 'keep-both')) { $expected += 'cleanup-user-data' }
                }
                if (($actual -join ',') -ne ($expected -join ',')) { throw "Unexpected actions for ${record}/${case}: $actual" }
                if ((Get-Content -LiteralPath (Join-Path $testDirectory 'checks.txt') -Raw).Trim() -ne 'defaults-checked') { throw 'Default checkbox check did not run.' }
                if ($case -eq 'cancel') {
                    if (!(Test-Path -LiteralPath (Join-Path $testDirectory 'app/marker.txt'))) { throw 'Cancel removed payload.' }
                    Invoke-TestProcess $uninstaller @('/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART')
                } else {
                    if (Test-Path -LiteralPath (Join-Path $testDirectory 'app/marker.txt')) { throw 'Confirmed uninstall left payload.' }
                    $messageLines = @(Get-Content -LiteralPath (Join-Path $testDirectory 'messages.txt'))
                    $messageKey = if ($case -in @('failure', 'exception')) { 'UninstallCompleteDataFailed' }
                        elseif ($case -in @('keep-data', 'keep-both')) { 'UninstallComplete' } else { 'UninstallCompleteDataRemoved' }
                    $messagePrefix = "$Language.$messageKey="
                    $expectedMessage = @($messages -split "`r?`n" | Where-Object { $_.StartsWith($messagePrefix) })[0].Substring($messagePrefix.Length)
                    if ($messageLines[-1] -ne $expectedMessage) { throw "Incorrect completion message for ${record}/${case}." }
                    if ($case -notin @('failure', 'exception') -and $messageLines.Count -ne 1) { throw 'Expected exactly one completion message.' }
                    if ($case -in @('failure', 'exception') -and $messageLines.Count -ne 2) { throw 'Cleanup failure warning was not displayed.' }
                }
                Write-Output "PASS entry=$entryMode runtime record=$record case=${case}: defaults, action order, payload and completion"
            }
        }
      }
    }
    if ($Preview) {
        if ($RuntimeRecord -eq 'missing') { Remove-Item -LiteralPath $configPath }
        else { Set-Content -LiteralPath $configPath -Value "[Installation]`nvsto_runtime_installed_by_wordlens=$RuntimeRecord" }
        Invoke-TestProcess $setup @('/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART', "/LANG=$Language")
        Write-Output "Preview directory: $testDirectory"
        Write-Output 'Cancel/Esc/close: actions.txt must contain only closed and app/marker.txt must remain.'
        Write-Output 'Uninstall: marker must disappear; runtime-removed and cleanup-user-data appear only when their checkboxes are selected.'
        # -Preview explicitly requests a visible interactive test window.
        Remove-Item -LiteralPath (Join-Path $testDirectory 'finished.txt') -ErrorAction SilentlyContinue
        $previewArguments = if ($PreviewEntry -eq 'direct') { @() } else { @('/SILENT', '/WORDLENSINTERACTIVE', '/NORESTART') }
        $previewInfo = [Diagnostics.ProcessStartInfo]::new($uninstaller)
        $previewInfo.UseShellExecute = $false
        foreach ($argument in $previewArguments) { $previewInfo.ArgumentList.Add($argument) }
        $previewProcess = [Diagnostics.Process]::Start($previewInfo)
        try { $previewProcess.WaitForExit() } finally { $previewProcess.Dispose() }
        if ($PreviewEntry -eq 'direct') {
            while (!(Test-Path -LiteralPath (Join-Path $testDirectory 'finished.txt'))) { Start-Sleep -Milliseconds 100 }
        }
        $previewActions = Get-Content -LiteralPath $actionsPath -Raw
        Copy-Item -LiteralPath $actionsPath -Destination (Join-Path $testDirectory 'preview-actions.txt')
        if ($previewActions.Trim() -eq 'closed') {
            if (!(Test-Path (Join-Path $testDirectory 'app/marker.txt'))) { throw 'Cancelled preview removed payload.' }
            Write-Output 'PASS cancelled preview performed no cleanup and kept the test payload'
            Invoke-TestProcess $uninstaller @('/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART')
        } else {
            if (Test-Path (Join-Path $testDirectory 'app/marker.txt')) { throw 'Confirmed preview did not remove payload.' }
            Write-Output "PASS confirmed preview removed only the test payload; actions: $($previewActions.Trim())"
        }
    }
} finally {
    if (!$Preview -and !$KeepArtifacts) {
        $testEntryKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\WordLens-Wizard-Tests-${testId}_is1"
        if (Test-Path -LiteralPath $testEntryKey) { Remove-Item -LiteralPath $testEntryKey -Recurse -Force }
        $resolvedDirectory = [IO.Path]::GetFullPath($testDirectory)
        $resolvedRoot = [IO.Path]::GetFullPath($testRoot) + [IO.Path]::DirectorySeparatorChar
        if (!$resolvedDirectory.StartsWith($resolvedRoot, [StringComparison]::OrdinalIgnoreCase)) { throw 'Test directory escapes workspace.' }
        if (Test-Path -LiteralPath $resolvedDirectory) { Remove-Item -LiteralPath $resolvedDirectory -Recurse -Force }
    }
}
