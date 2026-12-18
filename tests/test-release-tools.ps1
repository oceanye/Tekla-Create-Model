#requires -Version 7.0
$ErrorActionPreference = 'Stop'
$repositoryRoot = Split-Path -Parent $PSScriptRoot
Import-Module (Join-Path $repositoryRoot 'scripts/InstallerTools.psm1') -Force
$version = Get-ReleaseVersion $repositoryRoot
$project = Get-Content -Raw -LiteralPath (Join-Path $repositoryRoot 'CreateModuelSetup/CreateModuelSetup.vdproj')
if ((Get-InstallerProperty $project ProductVersion) -ne $version) { throw 'Version sources disagree.' }
foreach ($script in Get-ChildItem -LiteralPath (Join-Path $repositoryRoot 'scripts') -File) {
    $tokens = $null; $errors = $null
    [void][Management.Automation.Language.Parser]::ParseFile($script.FullName, [ref]$tokens, [ref]$errors)
    if ($errors.Count) { throw ($errors | Out-String) }
}
Write-Output 'PASS: release scripts parse and MSI version matches Version.props.'
$testRoot = Assert-ArtifactPath $repositoryRoot (Join-Path $repositoryRoot ('artifacts/version-tests/' + [guid]::NewGuid().ToString('N')))
try {
    foreach ($folder in @('scripts','build','CreateModuelSetup')) {
        New-Item -ItemType Directory -Path (Join-Path $testRoot $folder) -Force | Out-Null
    }
    foreach ($file in @('scripts/InstallerTools.psm1','scripts/set-version.ps1','build/Version.props','CreateModuelSetup/CreateModuelSetup.vdproj')) {
        Copy-Item -LiteralPath (Join-Path $repositoryRoot $file) -Destination (Join-Path $testRoot $file)
    }
    $numbers = $version.Split('.')
    $nextVersion = "$($numbers[0]).$($numbers[1]).$([int]$numbers[2] + 1)"
    & (Join-Path $testRoot 'scripts/set-version.ps1') -Version $nextVersion
    $updated = Get-Content -Raw -LiteralPath (Join-Path $testRoot 'CreateModuelSetup/CreateModuelSetup.vdproj')
    if ((Get-ReleaseVersion $testRoot) -ne $nextVersion -or (Get-InstallerProperty $updated ProductVersion) -ne $nextVersion) { throw 'Version bump was not synchronized.' }
    if ((Get-InstallerProperty $updated ProductCode) -eq (Get-InstallerProperty $project ProductCode)) { throw 'Major upgrade ProductCode was reused.' }
    if ((Get-InstallerProperty $updated UpgradeCode) -ne (Get-InstallerProperty $project UpgradeCode)) { throw 'Upgrade family changed.' }
    if ($updated.Contains("CreateTeklaModel-$version-x64.msi")) { throw 'Output filename version is stale.' }
    Write-Output 'PASS: version bump updates file names/ProductCode and preserves UpgradeCode.'
    foreach ($invalid in @($version, $nextVersion, '256.0.0', '1.0.65536', '1.2.3.4')) {
        $rejected = $false
        try { & (Join-Path $testRoot 'scripts/set-version.ps1') -Version $invalid } catch { $rejected = $true }
        if (-not $rejected) { throw "Invalid/reused version was accepted: $invalid" }
    }
    Write-Output 'PASS: reused, downgraded and invalid MSI versions are rejected.'
    $outsideRejected = $false
    try { Assert-ArtifactPath $repositoryRoot (Join-Path $repositoryRoot 'CreateModuel') | Out-Null } catch { $outsideRejected = $true }
    if (-not $outsideRejected) { throw 'Artifact deletion boundary is not enforced.' }
    Write-Output 'PASS: temporary cleanup is restricted to artifacts/.'
}
finally {
    if (Test-Path -LiteralPath $testRoot) {
        $safeTestRoot = Assert-ArtifactPath $repositoryRoot $testRoot
        Remove-Item -LiteralPath $safeTestRoot -Recurse -Force
    }
}
