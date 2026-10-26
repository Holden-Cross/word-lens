#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'DependencyDownload.psm1')

function Assert-VstoRuntime {
    param([string]$Path, [string]$Version)
    $signature = Get-AuthenticodeSignature -LiteralPath $Path
    if ($signature.Status -ne 'Valid' -or !$signature.SignerCertificate -or
        $signature.SignerCertificate.GetNameInfo([Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false) -cne 'Microsoft Corporation') {
        throw "Runtime Microsoft Authenticode validation failed: $Path"
    }
    if ((Get-Item -LiteralPath $Path).VersionInfo.FileVersion -ne $Version) { throw "Runtime version mismatch: $Path" }
}

function Resolve-WordLensVstoRuntime {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ToolsDirectory,
        [Parameter(Mandatory)][string]$DownloadUrl,
        [Parameter(Mandatory)][string]$Version,
        [Parameter(Mandatory)][ValidatePattern('^[0-9a-fA-F]{64}$')][string]$Sha256
    )
    return Resolve-WordLensDependencyDownload -Name 'VSTO Runtime' `
        -CachePath (Join-Path ([IO.Path]::GetFullPath($ToolsDirectory)) 'vstor_redist.exe') `
        -DownloadUrl $DownloadUrl -Sha256 $Sha256 -ValidateFile {
            param($Path)
            Assert-VstoRuntime -Path $Path -Version $Version
        }
}

Export-ModuleMember -Function Resolve-WordLensVstoRuntime
