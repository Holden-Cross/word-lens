#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'DependencyDownload.psm1')

function Test-InnoSetupVersion {
    param([string]$Path, [string]$Version)
    if (!(Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
    $info = (Get-Item -LiteralPath $Path).VersionInfo
    return ($info.ProductVersion -and $info.ProductVersion.Trim() -eq $Version) -or
        "$($info.FileMajorPart).$($info.FileMinorPart).$($info.FileBuildPart)" -eq $Version
}

function Assert-InnoSetupInstaller {
    param([string]$Path, [string]$Version)
    $signature = Get-AuthenticodeSignature -LiteralPath $Path
    if ($signature.Status -ne 'Valid' -or
        $signature.SignerCertificate.GetNameInfo([Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false) -cne 'Pyrsys B.V.') {
        throw "Inno Setup publisher signature validation failed: $Path"
    }
    if (!(Test-InnoSetupVersion -Path $Path -Version $Version)) { throw "Inno Setup installer version mismatch: $Path" }
}

function Test-InnoSetupCache {
    param([string]$Directory, [string]$Version, [string]$Sha256)
    try {
        $marker = Join-Path $Directory '.complete.json'
        if (!(Test-Path -LiteralPath $marker -PathType Leaf)) { return $false }
        $manifest = Get-Content -LiteralPath $marker -Raw | ConvertFrom-Json
        if ($manifest.Version -ne $Version -or $manifest.InstallerSha256 -ine $Sha256 -or !$manifest.Files) { return $false }
        foreach ($required in @('ISCC.exe', 'ISCmplr.dll', 'ISPP.dll', 'Default.isl', 'Setup.e32', 'SetupLdr.e32')) {
            if ($required -notin $manifest.Files.Name) { return $false }
        }
        foreach ($file in $manifest.Files) {
            # The cache manifest contains only files directly inside the portable directory.
            if ([IO.Path]::GetFileName($file.Name) -ne $file.Name) { return $false }
            $path = Join-Path $Directory $file.Name
            if (!(Test-Path -LiteralPath $path -PathType Leaf) -or
                (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -cne $file.Sha256) { return $false }
        }
        return Test-InnoSetupCompiler -Path (Join-Path $Directory 'ISCC.exe') -Version $Version
    } catch { return $false }
}

function Test-InnoSetupCompiler {
    param([string]$Path, [string]$Version)
    if (!(Test-Path -LiteralPath $Path -PathType Leaf)) { return $false }
    $output = & $Path --version
    return $LASTEXITCODE -eq 0 -and ([string]$output).Trim() -eq $Version
}

function Resolve-WordLensInnoSetup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ToolsDirectory,
        [Parameter(Mandatory)][ValidatePattern('^\d+\.\d+\.\d+$')][string]$Version,
        [Parameter(Mandatory)][string]$DownloadUrl,
        [Parameter(Mandatory)][ValidatePattern('^[0-9a-fA-F]{64}$')][string]$Sha256
    )
    $ToolsDirectory = [IO.Path]::GetFullPath($ToolsDirectory)
    $directory = Join-Path $ToolsDirectory "inno-setup-$Version-x64"
    $iscc = Join-Path $directory 'ISCC.exe'
    if (Test-InnoSetupCache -Directory $directory -Version $Version -Sha256 $Sha256) {
        Write-Host "Using cached portable Inno Setup $Version`: $iscc"
        return $iscc
    }
    $installer = Resolve-WordLensDependencyDownload -Name 'Inno Setup' `
        -CachePath (Join-Path $ToolsDirectory "innosetup-$Version-x64.exe") `
        -DownloadUrl $DownloadUrl -Sha256 $Sha256 -ValidateFile {
            param($Path)
            Assert-InnoSetupInstaller -Path $Path -Version $Version
        }
    $null = New-Item -ItemType Directory -Path $directory -Force
    $marker = Join-Path $directory '.complete.json'
    if (Test-Path -LiteralPath $marker) { Remove-Item -LiteralPath $marker -Force }
    Write-Host "Preparing portable Inno Setup $Version in $directory"
    # Start-Process joins ArgumentList into a Windows command line; quote DIR explicitly.
    $arguments = '/PORTABLE=1 /DIR="' + $directory + '" /NOICONS /CURRENTUSER /VERYSILENT /SUPPRESSMSGBOXES /NORESTART /TASKS=""'
    $process = Start-Process -FilePath $installer -ArgumentList $arguments -WindowStyle Hidden -Wait -PassThru
    if ($process.ExitCode -ne 0) { throw "Portable Inno Setup deployment failed (exit code $($process.ExitCode))." }
    if (!(Test-InnoSetupCompiler -Path $iscc -Version $Version)) { throw 'Portable Inno Setup compiler missing or version mismatch.' }
    $files = @(Get-ChildItem -LiteralPath $directory -File | ForEach-Object {
        @{ Name = $_.Name; Sha256 = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash }
    })
    @{ Version = $Version; InstallerSha256 = $Sha256.ToUpperInvariant(); Files = $files } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $marker -Encoding utf8
    if (!(Test-InnoSetupCache -Directory $directory -Version $Version -Sha256 $Sha256)) {
        Remove-Item -LiteralPath $marker -Force
        throw 'Portable Inno Setup deployment is incomplete.'
    }
    return $iscc
}

function Resolve-WordLensRepositoryInnoSetup {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Repository)
    $dependency = Get-Content -LiteralPath (Join-Path $Repository 'installer/Dependencies.json') -Raw | ConvertFrom-Json
    Resolve-WordLensInnoSetup -ToolsDirectory (Join-Path $Repository 'artifacts/installer-tools') `
        -Version $dependency.InnoSetup.Version -DownloadUrl $dependency.InnoSetup.Url -Sha256 $dependency.InnoSetup.Sha256
}

Export-ModuleMember -Function Resolve-WordLensInnoSetup, Resolve-WordLensRepositoryInnoSetup
