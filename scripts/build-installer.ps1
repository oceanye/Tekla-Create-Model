#requires -Version 7.0
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'InstallerTools.psm1') -Force
$repositoryRoot = Split-Path -Parent $PSScriptRoot
$source = Get-SourceIdentity $repositoryRoot
if ($source.Dirty) { throw '正式安装包要求干净的 Git 工作区。请先提交源码修改；普通应用构建仍可用于调试。' }
$version = Get-ReleaseVersion $repositoryRoot
$projectPath = Join-Path $repositoryRoot 'CreateModuelSetup/CreateModuelSetup.vdproj'
$projectText = Get-Content -Raw -LiteralPath $projectPath
if ((Get-InstallerProperty $projectText 'ProductVersion') -ne $version) { throw '版本不一致，请使用 scripts/set-version.ps1 同步更新。' }
$productCode = Get-InstallerProperty $projectText 'ProductCode'
$upgradeCode = Get-InstallerProperty $projectText 'UpgradeCode'
$shortCommit = $source.Commit.Substring(0, 12)
$versionDirectory = Assert-ArtifactPath $repositoryRoot (Join-Path $repositoryRoot "artifacts/setup/Release/$version")
if (Test-Path -LiteralPath $versionDirectory) {
    foreach ($existingRelease in Get-ChildItem -LiteralPath $versionDirectory -Filter release.json -Recurse -File) {
        $existingIdentity = Get-Content -Raw -LiteralPath $existingRelease.FullName | ConvertFrom-Json
        if ($existingIdentity.gitCommit -ne $source.Commit) { throw "版本 $version 已用于其他提交。请先递增版本，不能复用已发布版本号。" }
    }
}
$destination = Assert-ArtifactPath $repositoryRoot (Join-Path $repositoryRoot "artifacts/setup/Release/$version/$shortCommit")
if (Test-Path -LiteralPath $destination) { throw "已存在该提交的安装包，拒绝覆盖：$destination" }
$work = Assert-ArtifactPath $repositoryRoot (Join-Path $repositoryRoot ('artifacts/installer-work/' + [guid]::NewGuid().ToString('N')))
$payload = Join-Path $work 'payload'
$package = Join-Path $work 'package'
New-Item -ItemType Directory -Path $payload, $package -Force | Out-Null
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Installer/vswhere.exe'
$visualStudio = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -property installationPath | Select-Object -First 1
if (-not $visualStudio) { throw 'Visual Studio with MSBuild was not found.' }
$msbuild = Join-Path $visualStudio 'MSBuild/Current/Bin/MSBuild.exe'
$devenv = Join-Path $visualStudio 'Common7/IDE/devenv.com'
$setupTool = Join-Path $visualStudio 'Common7/IDE/CommonExtensions/Microsoft/VSI/DisableOutOfProcBuild/DisableOutOfProcBuild.exe'
if (-not (Test-Path -LiteralPath $setupTool)) { throw 'Install Microsoft Visual Studio Installer Projects before packaging.' }
$applicationProject = Join-Path $repositoryRoot 'CreateModuel/Tekla_Model-Create_Tekla_Model.csproj'
& $msbuild $applicationProject /t:Restore /p:RestorePackagesConfig=true "/p:SolutionDir=$repositoryRoot/" /v:minimal /nologo
if ($LASTEXITCODE -ne 0) { throw 'NuGet restore failed.' }
& $msbuild $applicationProject /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /v:minimal /nologo
if ($LASTEXITCODE -ne 0) { throw 'Release application build failed.' }
$applicationOutput = Join-Path $repositoryRoot 'CreateModuel/bin/Release'
$buildInfo = Get-Content -Raw -LiteralPath (Join-Path $applicationOutput 'build-info.json') | ConvertFrom-Json
if ($buildInfo.dirty -or $buildInfo.gitCommit -ne $source.Commit -or $buildInfo.version -ne $version -or $buildInfo.architecture -ne 'x64') {
    throw 'Application build identity does not match the clean source revision.'
}
$binaryInfo = [Diagnostics.FileVersionInfo]::GetVersionInfo((Join-Path $applicationOutput 'CreateModuel.exe'))
if ($binaryInfo.FileVersion -ne "$version.0" -or $binaryInfo.ProductVersion -ne "$version+$($source.Commit)") {
    throw 'Executable version resources do not match build-info.json.'
}
$runtimeFiles = @(Get-ChildItem -LiteralPath $applicationOutput -File | Where-Object {
    $_.Extension -eq '.dll' -or $_.Name -in @('CreateModuel.exe', 'CreateModuel.exe.config', 'build-info.json')
}) + @(Get-Item -LiteralPath (Join-Path $repositoryRoot 'CreateModuel/H_Profile_Standard.txt'))
$declaredFiles = @([regex]::Matches($projectText, '(?m)^\s*"SourcePath" = "8:(\.\.\\\\CreateModuel\\\\[^"\r\n]+)"') | ForEach-Object {
    [IO.Path]::GetFileName($_.Groups[1].Value.Replace('\\', '\'))
})
if (Compare-Object @($runtimeFiles.Name | Sort-Object) @($declaredFiles | Sort-Object)) {
    throw '安装工程的明确文件清单与编译结果不一致，请检查新增或遗留依赖。'
}
foreach ($file in $runtimeFiles) { Copy-Item -LiteralPath $file.FullName -Destination $payload }
$projectText = [regex]::Replace($projectText, '("SourcePath" = "8:)(\.\.\\\\CreateModuel\\\\[^"\r\n]+)(")', {
    param($match)
    $fileName = [IO.Path]::GetFileName($match.Groups[2].Value.Replace('\\', '\'))
    return $match.Groups[1].Value + (Join-Path $payload $fileName).Replace('\', '\\') + $match.Groups[3].Value
})
$msiName = "CreateTeklaModel-$version-x64.msi"
$msiPath = Join-Path $package $msiName
$projectText = [regex]::Replace($projectText, '("OutputFilename" = "8:)[^"\r\n]+(")', {
    param($match)
    return $match.Groups[1].Value + $msiPath.Replace('\', '\\') + $match.Groups[2].Value
})
$packageCode = '{' + [guid]::NewGuid().ToString().ToUpperInvariant() + '}'
$projectText = [regex]::Replace($projectText, '"PackageCode" = "8:\{[^}]+\}"', ('"PackageCode" = "8:' + $packageCode + '"'))
[IO.File]::WriteAllText((Join-Path $work 'CreateModuelSetup.vdproj'), $projectText, [Text.UTF8Encoding]::new($true))
$temporarySolution = Get-Content -Raw -LiteralPath (Join-Path $repositoryRoot 'Tekla-Create-Model.sln')
$temporarySolution = $temporarySolution.Replace('CreateModuel\Tekla_Model-Create_Tekla_Model.csproj', $applicationProject)
$temporarySolution = $temporarySolution.Replace('CreateModuelSetup\CreateModuelSetup.vdproj', 'CreateModuelSetup.vdproj')
# Keep the solution platform definition, but package the already-frozen payload only.
$temporarySolution = [regex]::Replace($temporarySolution, '(?ms)^\s*ProjectSection\(ProjectDependencies\).*?EndProjectSection\r?\n', '')
$temporarySolution = [regex]::Replace($temporarySolution, '(?m)^.*\{A073F518-1013-4A07-9F37-6DE6C35A93DE\}.*Build\.0.*\r?\n', '')
$solutionPath = Join-Path $work 'Installer.sln'
[IO.File]::WriteAllText($solutionPath, $temporarySolution, [Text.UTF8Encoding]::new($true))
Push-Location (Split-Path -Parent $setupTool)
try { & $setupTool; $toolExit = $LASTEXITCODE } finally { Pop-Location }
if ($toolExit -ne 0) { throw 'Could not configure Visual Studio command-line installer builds.' }
$logs = Join-Path $repositoryRoot 'artifacts/logs'
New-Item -ItemType Directory -Path $logs -Force | Out-Null
$logPath = Join-Path $logs "setup-$version-$shortCommit.log"
& $devenv $solutionPath /Rebuild 'Release|Any CPU' /Project CreateTeklaModelSetup /ProjectConfig Release /Out $logPath
if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $msiPath) -or -not (Test-Path -LiteralPath (Join-Path $package 'setup.exe'))) {
    throw "MSI/bootstrapper were not produced successfully. See $logPath"
}
$identity = Test-InstallerPayload $repositoryRoot $msiPath $payload $work $version $source.Commit $productCode $upgradeCode
$finalSource = Get-SourceIdentity $repositoryRoot
if ($finalSource.Dirty -or $finalSource.Commit -ne $source.Commit) { throw '源码在打包过程中发生变化，拒绝发布安装包。' }
$runtimeManifest = @(Get-ChildItem -LiteralPath $payload -File | Sort-Object Name | ForEach-Object {
    [ordered]@{ name = $_.Name; bytes = $_.Length; sha256 = (Get-FileHash -LiteralPath $_.FullName).Hash.ToLowerInvariant() }
})
$packages = @($msiName, 'setup.exe') | ForEach-Object {
    $file = Get-Item -LiteralPath (Join-Path $package $_)
    [ordered]@{ name = $file.Name; bytes = $file.Length; sha256 = (Get-FileHash -LiteralPath $file.FullName).Hash.ToLowerInvariant() }
}
$release = [ordered]@{
    schemaVersion = 1; product = 'CreateTeklaModel'; version = $version; gitCommit = $source.Commit
    dirty = $false; configuration = 'Release'; architecture = 'x64'; buildTimeUtc = $buildInfo.buildTimeUtc
    productCode = $productCode; upgradeCode = $upgradeCode; packageCode = $identity.PackageCode
    installerPayloadVerified = $true; packages = @($packages); installedFiles = $runtimeManifest
}
$release | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $package 'release.json') -Encoding utf8
Get-ChildItem -LiteralPath $package -File | Where-Object Name -ne 'SHA256SUMS.txt' | Sort-Object Name | ForEach-Object {
    (Get-FileHash -LiteralPath $_.FullName).Hash.ToLowerInvariant() + '  ' + $_.Name
} | Set-Content -LiteralPath (Join-Path $package 'SHA256SUMS.txt') -Encoding ascii
# Publish the complete four-file directory only after all validation succeeds.
$safePackage = Assert-ArtifactPath $repositoryRoot $package
$safeDestination = Assert-ArtifactPath $repositoryRoot $destination
New-Item -ItemType Directory -Path (Split-Path -Parent $safeDestination) -Force | Out-Null
Move-Item -LiteralPath $safePackage -Destination $safeDestination
# Only the unique, verified temporary directory for this run is removed.
$safeWork = Assert-ArtifactPath $repositoryRoot $work
Remove-Item -LiteralPath $safeWork -Recurse -Force
Write-Output "安装包已生成并逐文件核验：$destination"
