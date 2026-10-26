#Requires -Version 7.0
[CmdletBinding()]
param(
    [string]$ChineseMessagesPath,
    [string]$CertificateThumbprint,
    [string]$OutputDirectory
)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
$outputRoot = Join-Path $repo 'artifacts'
if ($PSBoundParameters.ContainsKey('OutputDirectory')) {
    if ([string]::IsNullOrWhiteSpace($OutputDirectory)) { throw 'OutputDirectory must not be empty.' }
    $outputRoot = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDirectory)
    if (Test-Path -LiteralPath $outputRoot) {
        if (!(Test-Path -LiteralPath $outputRoot -PathType Container) -or
            @(Get-ChildItem -LiteralPath $outputRoot -Force).Count -gt 0) {
            throw 'OutputDirectory must not exist or must be an empty directory.'
        }
    }
}
$outputRoot = [IO.Path]::GetFullPath($outputRoot)
$build = [IO.Path]::GetFullPath((Join-Path $outputRoot 'installer'))
$resolvedOutputRoot = [IO.Path]::TrimEndingDirectorySeparator($outputRoot) + [IO.Path]::DirectorySeparatorChar
if (!$build.StartsWith($resolvedOutputRoot, [StringComparison]::OrdinalIgnoreCase)) { throw 'Installer build directory escapes output directory.' }
if (Test-Path -LiteralPath $build) {
    Remove-Item -LiteralPath $build -Recurse -Force
}
$environment = & (Join-Path $PSScriptRoot 'Initialize-Environment.ps1') -CertificateThumbprint $CertificateThumbprint -Configuration Release
$cert = $environment.Certificate
$vs = $environment.VisualStudio
Import-Module (Join-Path $PSScriptRoot 'InnoSetup.psm1') -Force
Import-Module (Join-Path $PSScriptRoot 'VstoRuntime.psm1') -Force
$dependency = Get-Content -Raw (Join-Path $repo 'installer/Dependencies.json') | ConvertFrom-Json
$rsa = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($cert)
try { $publicKey = $rsa.ToXmlString($false) } finally { $rsa.Dispose() }
$tools = Join-Path $repo 'artifacts/installer-tools'
$IsccPath = Resolve-WordLensRepositoryInnoSetup -Repository $repo
$RuntimePath = Resolve-WordLensVstoRuntime -ToolsDirectory $tools -DownloadUrl $dependency.VstoRuntime.Url -Version $dependency.VstoRuntime.Version -Sha256 $dependency.VstoRuntime.Sha256
if (!$ChineseMessagesPath) { $ChineseMessagesPath = Join-Path $repo 'installer/ChineseSimplified.isl' }
foreach ($file in @($IsccPath, $RuntimePath, $ChineseMessagesPath)) {
    if (!(Test-Path -LiteralPath $file -PathType Leaf)) { throw "Required build input missing: $file" }
}
[xml]$props = Get-Content (Join-Path $repo 'Directory.Build.props')
$version = [string]$props.Project.PropertyGroup.Version
if ($version -notmatch '^\d+\.\d+\.\d+$') { throw 'Installer requires a three-part numeric version.' }
$payload = Join-Path $build 'payload'
$null = New-Item -ItemType Directory -Force $payload
# Preserve Microsoft's VSTO manifest generation; suppress development registration and inclusion writes.
[xml]$targets = Get-Content -LiteralPath $vs.OfficeTargetsPath
$ns = [Xml.XmlNamespaceManager]::new($targets.NameTable)
$ns.AddNamespace('m', 'http://schemas.microsoft.com/developer/msbuild/2003')
$target = $targets.SelectSingleNode('//m:Target[@Name="VisualStudioForApplicationsBuild"]', $ns)
$inclusion = $target.SelectSingleNode('m:SetInclusionListEntry', $ns)
if (!$target -or !$inclusion) { throw 'Unsupported VSTO build targets: review packaging isolation.' }
$null = $target.RemoveChild($inclusion)
$isolated = '<Project xmlns="http://schemas.microsoft.com/developer/msbuild/2003">' + $target.OuterXml.Replace(' xmlns="http://schemas.microsoft.com/developer/msbuild/2003"', '') + '<Target Name="RegisterOfficeAddin" /><Target Name="VSTOClean" /></Project>'
$isolatedPath = Join-Path $build 'Packaging.targets'
Set-Content -LiteralPath $isolatedPath -Value $isolated -Encoding utf8
$buildArgs = @(
    (Join-Path $repo 'src/WordLens.AddIn/WordLens.AddIn.csproj'),
    '/t:Build', '/m:1', '/v:minimal', '/p:Configuration=Release', '/p:UseSharedCompilation=false',
    '/p:DebugSymbols=false', '/p:DebugType=None',
    "/p:ManifestCertificateThumbprint=$($cert.Thumbprint)", "/p:WordLensPackagingTargets=$isolatedPath",
    "/p:OutputPath=$payload\", "/p:ApplicationVersion=$version.0",
    "/p:VSToolsPath=$(Split-Path (Split-Path $vs.OfficeTargetsPath -Parent) -Parent)"
)
& $vs.MSBuildPath @buildArgs
if ($LASTEXITCODE -ne 0) { throw 'Release build failed.' }
$escapedKey = $publicKey.Replace('"', '""')
$identitySource = 'namespace WordLens.Setup { internal static class ReleaseIdentity { internal const string PublicKey = @"' + $escapedKey + '"; internal const string Version = "' + $version + '"; } }'
$generated = Join-Path $build 'ReleaseIdentity.cs'
Set-Content -LiteralPath $generated -Value $identitySource -Encoding utf8
$csc = Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'
$helper = Join-Path $payload 'WordLens.Setup.exe'
& $csc /nologo /target:exe /platform:x64 /optimize+ "/out:$helper" /r:System.Xml.Linq.dll /r:System.Security.dll (Join-Path $repo 'src/WordLens.Setup/Program.cs') (Join-Path $repo 'src/WordLens.Setup/SetupLogWatcher.cs') (Join-Path $repo 'src/WordLens.Setup/UninstallRelaunch.cs') (Join-Path $repo 'src/WordLens.Core/AppConfiguration.cs') $generated
if ($LASTEXITCODE -ne 0) { throw 'Setup helper compilation failed.' }
foreach ($manifest in @('WordLens.AddIn.dll.manifest', 'WordLens.AddIn.vsto')) {
    & $helper verify (Join-Path $payload $manifest)
    if ($LASTEXITCODE -ne 0) { throw "Manifest signature verification failed: $manifest" }
    [xml]$xml = Get-Content -LiteralPath (Join-Path $payload $manifest)
    foreach ($node in $xml.SelectNodes('//*[local-name()="dependentAssembly" and @dependencyType="install"] | //*[local-name()="file" and @name]')) {
        $relative = if ($node.HasAttribute('codebase')) { $node.GetAttribute('codebase') } else { $node.GetAttribute('name') }
        $file = Join-Path $payload ([Uri]::UnescapeDataString($relative))
        if (![IO.Path]::GetFullPath($file).StartsWith([IO.Path]::GetFullPath($payload) + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) { throw 'Manifest path escapes payload.' }
        $hash = $node.SelectSingleNode('.//*[local-name()="DigestValue"]')
        $method = $node.SelectSingleNode('.//*[local-name()="DigestMethod"]')
        if (!$hash -or !$method -or !$method.Algorithm.EndsWith('sha256')) { throw "Unsupported manifest hash: $relative" }
        $actual = [Convert]::ToBase64String([Security.Cryptography.SHA256]::HashData([IO.File]::ReadAllBytes($file)))
        if ($actual -cne $hash.InnerText) { throw "Payload digest mismatch: $relative" }
    }
}
Copy-Item (Join-Path $repo 'installer/Installation.md') (Join-Path $payload 'Installation.md')
Copy-Item (Join-Path $repo 'LICENSE') (Join-Path $payload 'LICENSE')
$out = Join-Path $outputRoot 'releases'
$null = New-Item -ItemType Directory -Force $out
& $IsccPath "/DPayload=$payload" "/DHelper=$helper" "/DRuntime=$RuntimePath" "/DRuntimeSha256=$($dependency.VstoRuntime.Sha256)" "/DChineseMessages=$ChineseMessagesPath" "/DOutput=$out" "/DAppVersion=$version" (Join-Path $repo 'installer/WordLens.iss')
if ($LASTEXITCODE -ne 0) { throw 'Installer compilation failed.' }
$exe = Join-Path $out "WordLens-$version-win-x64-setup.exe"
$hash = Get-FileHash -LiteralPath $exe -Algorithm SHA256
"$($hash.Hash)  $([IO.Path]::GetFileName($exe))" | Set-Content -LiteralPath "$exe.sha256" -Encoding ascii
Write-Output "Build directory: $build"
Write-Output "Installer: $exe"
