function Get-WordLensVisualStudio {
    $vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Installer/vswhere.exe'
    if (Test-Path -LiteralPath $vswhere) {
        & $vswhere -all -products '*' -property installationPath | Sort-Object -Unique
        if ($LASTEXITCODE -ne 0) { throw 'Visual Studio discovery failed.' }
    }
}

function Resolve-WordLensVisualStudio {
    [CmdletBinding()]
    param([string[]]$Installations = @(Get-WordLensVisualStudio))
    foreach ($installation in @($Installations | Sort-Object -Unique)) {
        $msbuild = Join-Path $installation 'MSBuild/Current/Bin/MSBuild.exe'
        if (!(Test-Path -LiteralPath $msbuild -PathType Leaf)) { continue }
        $targetsRoot = Join-Path $installation 'MSBuild/Microsoft/VisualStudio'
        if (!(Test-Path -LiteralPath $targetsRoot -PathType Container)) { continue }
        $targets = Get-ChildItem -LiteralPath $targetsRoot -Recurse -File -Filter Microsoft.VisualStudio.Tools.Office.targets |
            Sort-Object FullName | Select-Object -First 1
        if ($targets) {
            return [pscustomobject]@{
                InstallationPath = $installation
                MSBuildPath = $msbuild
                OfficeTargetsPath = $targets.FullName
            }
        }
    }
    throw 'Visual Studio with both MSBuild and Office/SharePoint development tools is required.'
}

function Test-WordLensPiaIdentity {
    param([Reflection.AssemblyName]$Identity)
    $publicKeyToken = $Identity.GetPublicKeyToken()
    if (-not $publicKeyToken -or $publicKeyToken.Length -ne 8) { return $false }
    $token = [Convert]::ToHexString($publicKeyToken).ToLowerInvariant()
    $Identity.Name -in @('Microsoft.Office.Interop.Word', 'office') -and
        $Identity.Version.Major -eq 15 -and $token -eq '71e9bce111e9429c'
}

function Resolve-WordLensOfficePia {
    [CmdletBinding()]
    param(
        [string[]]$VisualStudioRoots = @(Get-WordLensVisualStudio),
        [string[]]$SharedRoots = @(
            (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Shared/Visual Studio Tools for Office/PIA'),
            (Join-Path $env:ProgramFiles 'Microsoft Visual Studio/Shared/Visual Studio Tools for Office/PIA')
        ),
        [string[]]$GacRoots = @(
            (Join-Path $env:SystemRoot 'assembly/GAC_MSIL'),
            (Join-Path $env:SystemRoot 'Microsoft.NET/assembly/GAC_MSIL')
        )
    )
    $roots = @($VisualStudioRoots | Sort-Object -Unique) + @($SharedRoots)
    $candidates = @(
        foreach ($root in $roots) {
            if (Test-Path -LiteralPath $root) {
                Get-ChildItem -LiteralPath $root -Recurse -File -Filter '*.dll' -ErrorAction Stop |
                    Where-Object { $_.Name -in @('Microsoft.Office.Interop.Word.dll', 'office.dll') } |
                    Sort-Object FullName
            }
        }
        foreach ($root in $GacRoots) {
            foreach ($name in @('Microsoft.Office.Interop.Word', 'office')) {
                $directory = Join-Path $root $name
                if (Test-Path -LiteralPath $directory) {
                    Get-ChildItem -LiteralPath $directory -Recurse -File -Filter '*.dll' | Sort-Object FullName
                }
            }
        }
    )
    $found = @{}
    foreach ($candidate in $candidates) {
        try { $identity = [Reflection.AssemblyName]::GetAssemblyName($candidate.FullName) }
        catch { continue }
        if ((Test-WordLensPiaIdentity $identity) -and
            -not $found.ContainsKey($identity.Name)) {
            $found[$identity.Name] = $candidate.FullName
        }
    }
    foreach ($name in @('Microsoft.Office.Interop.Word', 'office')) {
        if (-not $found.ContainsKey($name)) {
            throw "Office PIA not found: $name, major version 15, PublicKeyToken=71e9bce111e9429c. Install the Visual Studio Office/SharePoint development tools or Office PIAs."
        }
    }
    [pscustomobject]@{ WordPiaPath = $found['Microsoft.Office.Interop.Word']; OfficePiaPath = $found['office'] }
}

function Write-WordLensOfficeProps {
    param([Parameter(Mandatory)]$Pia, [Parameter(Mandatory)][string]$Repository)
    $artifacts = Join-Path $Repository 'artifacts'
    $null = New-Item -ItemType Directory -Path $artifacts -Force
    $document = [xml]'<Project><PropertyGroup /></Project>'
    foreach ($name in @('WordPiaPath', 'OfficePiaPath')) {
        $element = $document.CreateElement($name)
        # Escape MSBuild special characters as well as XML markup.
        $value = [string]$Pia.$name
        foreach ($character in @('%', '$', '@', "'", ';', '?', '*', '(', ')')) {
            $value = $value.Replace($character, ('%{0:X2}' -f [int][char]$character))
        }
        $element.InnerText = $value
        $null = $document.SelectSingleNode('/Project/PropertyGroup').AppendChild($element)
    }
    $document.Save((Join-Path $artifacts 'WordLens.Office.props'))
    Write-Host "Word PIA: $($Pia.WordPiaPath)"
    Write-Host "Office PIA: $($Pia.OfficePiaPath)"
}

Export-ModuleMember -Function Get-WordLensVisualStudio, Resolve-WordLensVisualStudio, Resolve-WordLensOfficePia, Write-WordLensOfficeProps
