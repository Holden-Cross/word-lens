#Requires -Version 7.0
$ErrorActionPreference = 'Stop'

function Resolve-WordLensDependencyDownload {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$CachePath,
        [Parameter(Mandatory)][string]$DownloadUrl,
        [Parameter(Mandatory)][ValidatePattern('^[0-9a-fA-F]{64}$')][string]$Sha256,
        [Parameter(Mandatory)][scriptblock]$ValidateFile
    )
    $CachePath = [IO.Path]::GetFullPath($CachePath)
    $validate = {
        param($Path)
        if ((Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash -ine $Sha256) {
            throw "$Name SHA256 mismatch: $Path"
        }
        $null = & $ValidateFile $Path
    }
    if (Test-Path -LiteralPath $CachePath -PathType Leaf) {
        try { & $validate $CachePath }
        catch { throw "$Name cache validation failed. Remove '$CachePath' and retry. $($_.Exception.Message)" }
        Write-Host "Using cached $Name`: $CachePath"
        return $CachePath
    }
    $null = New-Item -ItemType Directory -Path (Split-Path $CachePath -Parent) -Force
    $temporary = "$CachePath.$([Guid]::NewGuid().ToString('N')).download"
    try {
        Write-Host "Downloading $Name from $DownloadUrl"
        Invoke-WebRequest -Uri $DownloadUrl -OutFile $temporary -ErrorAction Stop
        & $validate $temporary
        Move-Item -LiteralPath $temporary -Destination $CachePath
    } catch {
        throw "$Name download or validation failed: $($_.Exception.Message)"
    } finally {
        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force }
    }
    return $CachePath
}

Export-ModuleMember -Function Resolve-WordLensDependencyDownload
