#requires -Version 7.0
[CmdletBinding()]
param([Parameter(Mandatory)][ValidatePattern('^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$')][string]$Version)
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'InstallerTools.psm1') -Force
$repositoryRoot = Split-Path -Parent $PSScriptRoot
$current = Get-ReleaseVersion $repositoryRoot
$numbers = $Version.Split('.') | ForEach-Object { [int]$_ }
if ($numbers[0] -gt 255 -or $numbers[1] -gt 255 -or $numbers[2] -gt 65535) { throw '版本号超出 Windows Installer 限制。' }
if ([version]$Version -le [version]$current) { throw "新版本必须大于 $current，避免复用已发布版本。" }
$projectPath = Join-Path $repositoryRoot 'CreateModuelSetup/CreateModuelSetup.vdproj'
$project = Get-Content -Raw -LiteralPath $projectPath
if ((Get-InstallerProperty $project 'ProductVersion') -ne $current) { throw '当前版本文件与安装工程不一致，请先修复。' }
$productCode = '{' + [guid]::NewGuid().ToString().ToUpperInvariant() + '}'
$packageCode = '{' + [guid]::NewGuid().ToString().ToUpperInvariant() + '}'
$project = $project.Replace('"ProductVersion" = "8:' + $current + '"', '"ProductVersion" = "8:' + $Version + '"')
$project = $project.Replace("CreateTeklaModel-$current-x64.msi", "CreateTeklaModel-$Version-x64.msi")
$oldProductCode = Get-InstallerProperty $project 'ProductCode'
$oldPackageCode = Get-InstallerProperty $project 'PackageCode'
$project = $project.Replace('"ProductCode" = "8:' + $oldProductCode + '"', '"ProductCode" = "8:' + $productCode + '"')
$project = $project.Replace('"PackageCode" = "8:' + $oldPackageCode + '"', '"PackageCode" = "8:' + $packageCode + '"')
$versionPath = Join-Path $repositoryRoot 'build/Version.props'
$versionText = Get-Content -Raw -LiteralPath $versionPath
$versionText = $versionText.Replace("<ProductVersion>$current</ProductVersion>", "<ProductVersion>$Version</ProductVersion>")
[IO.File]::WriteAllText($versionPath, $versionText, [Text.UTF8Encoding]::new($false))
[IO.File]::WriteAllText($projectPath, $project, [Text.UTF8Encoding]::new($true))
Write-Output "版本 $current -> $Version；ProductCode 已更新，UpgradeCode 保持不变。请测试并提交后运行 build-installer.ps1。"
