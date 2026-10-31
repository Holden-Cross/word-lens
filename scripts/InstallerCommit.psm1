function Get-WordLensInstallerCommit {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Repository)

    try {
        if (!(Test-Path -LiteralPath (Join-Path $Repository '.git'))) { return '' }
        $git = @(Get-Command git -CommandType Application -ErrorAction Stop)[0]
        # Missing HEAD and other Git failures are optional build metadata failures.
        $PSNativeCommandUseErrorActionPreference = $false
        $commit = @(& $git.Source -C $Repository rev-parse --verify 'HEAD^{commit}' 2>$null)
        if ($LASTEXITCODE -eq 0 -and $commit.Count -eq 1 -and
            $commit[0] -cmatch '^(?:[0-9a-fA-F]{40}|[0-9a-fA-F]{64})$') {
            return $commit[0].ToLowerInvariant()
        }
    } catch {
        # Source archives and machines without Git must still be packageable.
    }
    return ''
}

Export-ModuleMember -Function Get-WordLensInstallerCommit
