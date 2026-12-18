Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-SourceIdentity {
    param([string]$RepositoryRoot)
    $commit = (& git -C $RepositoryRoot rev-parse HEAD).Trim()
    if ($LASTEXITCODE -ne 0) { throw 'Cannot read Git commit.' }
    $status = @(& git -C $RepositoryRoot status --porcelain --untracked-files=normal)
    if ($LASTEXITCODE -ne 0) { throw 'Cannot read Git status.' }
    return [pscustomobject]@{ Commit = $commit; Dirty = $status.Count -gt 0 }
}

function Get-ReleaseVersion {
    param([string]$RepositoryRoot)
    [xml]$versionFile = Get-Content -Raw -LiteralPath (Join-Path $RepositoryRoot 'build/Version.props')
    $version = [string]$versionFile.Project.PropertyGroup.ProductVersion
    if ($version -notmatch '^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$') { throw "Invalid MSI version: $version" }
    $numbers = $version.Split('.') | ForEach-Object { [int]$_ }
    if ($numbers[0] -gt 255 -or $numbers[1] -gt 255 -or $numbers[2] -gt 65535) { throw 'Version exceeds Windows Installer limits.' }
    return $version
}

function Get-InstallerProperty {
    param([string]$Text, [string]$Name)
    $found = @([regex]::Matches($Text, '(?m)^\s*"' + [regex]::Escape($Name) + '" = "8:([^"\r\n]+)"\s*$'))
    if ($Name -eq 'ProductCode') { $found = @($found | Where-Object { $_.Groups[1].Value -match '^\{[A-Fa-f0-9-]+\}$' }) }
    if ($found.Count -ne 1) { throw "Expected one installer property: $Name" }
    return $found[0].Groups[1].Value
}

function Assert-ArtifactPath {
    param([string]$RepositoryRoot, [string]$Path)
    $artifactRoot = [IO.Path]::GetFullPath((Join-Path $RepositoryRoot 'artifacts'))
    $absolute = [IO.Path]::GetFullPath($Path)
    if (-not $absolute.StartsWith($artifactRoot + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) {
        throw "Refusing artifact operation outside $artifactRoot : $absolute"
    }
    $parent = $absolute
    while ($parent -and $parent.Length -ge $artifactRoot.Length) {
        if ((Test-Path -LiteralPath $parent) -and ((Get-Item -LiteralPath $parent -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
            throw "Refusing artifact operation through a reparse point: $parent"
        }
        $parent = [IO.Path]::GetDirectoryName($parent)
    }
    return $absolute
}

function Read-MsiRows {
    param($Database, [string]$Query, [int]$ColumnCount)
    $view = $Database.OpenView($Query)
    try {
        [void]$view.Execute()
        while ($record = $view.Fetch()) {
            $row = for ($column = 1; $column -le $ColumnCount; $column++) { $record.StringData($column) }
            [pscustomobject]@{ Values = [string[]]$row }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($record)
        }
    }
    finally {
        [void]$view.Close()
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($view)
    }
}

function Get-MsiIdentity {
    param([string]$Path)
    $installer = New-Object -ComObject WindowsInstaller.Installer
    $database = $installer.OpenDatabase([IO.Path]::GetFullPath($Path), 0)
    try {
        $properties = @{}
        foreach ($row in (Read-MsiRows $database 'SELECT `Property`, `Value` FROM `Property`' 2)) { $properties[$row.Values[0]] = $row.Values[1] }
        $summary = $database.SummaryInformation(0)
        $template = $summary.Property(7)
        $packageCode = $summary.Property(9)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($summary)
        $files = @(Read-MsiRows $database 'SELECT `FileName`, `Version` FROM `File`' 2 | ForEach-Object {
            [pscustomobject]@{ Name = ($_.Values[0] -split '\|')[-1]; Version = $_.Values[1] }
        })
        $conditions = @(Read-MsiRows $database 'SELECT `Condition`, `Description` FROM `LaunchCondition`' 2 | ForEach-Object {
            [pscustomobject]@{ Condition = $_.Values[0]; Description = $_.Values[1] }
        })
        return [pscustomobject]@{
            Properties = $properties; Template = $template; PackageCode = $packageCode
            Files = $files; Conditions = $conditions
        }
    }
    finally {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($database)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($installer)
    }
}

function Test-InstallerPayload {
    param([string]$RepositoryRoot, [string]$MsiPath, [string]$PayloadPath, [string]$WorkPath,
        [string]$Version, [string]$Commit, [string]$ProductCode, [string]$UpgradeCode)
    $identity = Get-MsiIdentity $MsiPath
    if ($identity.Properties.ProductVersion -ne $Version -or $identity.Properties.ProductCode -ne $ProductCode -or
        $identity.Properties.UpgradeCode -ne $UpgradeCode -or $identity.Properties.ProductName -ne 'CreateTeklaModel') {
        throw 'MSI product identity does not match the release source.'
    }
    if ($identity.Template -notmatch '^x64;') { throw 'Installer must target x64.' }
    if (-not ($identity.Conditions | Where-Object { $_.Condition -match 'NETFRAMEWORK472.*461808' })) {
        throw 'MSI is missing the .NET Framework 4.7.2 launch condition.'
    }
    $expected = @(Get-ChildItem -LiteralPath $PayloadPath -File)
    $actualNames = @($identity.Files.Name)
    if (Compare-Object @($expected.Name | Sort-Object) @($actualNames | Sort-Object)) { throw 'Unexpected or missing files in MSI.' }
    $extractPath = Assert-ArtifactPath $RepositoryRoot (Join-Path $WorkPath 'extracted')
    $extractLog = Join-Path $WorkPath 'extract.log'
    New-Item -ItemType Directory -Path $extractPath -Force | Out-Null
    $process = Start-Process -FilePath msiexec.exe -ArgumentList @('/a', ('"' + $MsiPath + '"'), '/qn',
        ('TARGETDIR="' + $extractPath + '"'), '/L*v', ('"' + $extractLog + '"')) -WindowStyle Hidden -Wait -PassThru
    if ($process.ExitCode -ne 0) { throw "Administrative extraction failed ($($process.ExitCode)): $extractLog" }
    foreach ($file in $expected) {
        $extracted = @(Get-ChildItem -LiteralPath $extractPath -Recurse -File | Where-Object Name -eq $file.Name)
        if ($extracted.Count -ne 1 -or (Get-FileHash -LiteralPath $extracted[0].FullName).Hash -ne (Get-FileHash -LiteralPath $file.FullName).Hash) {
            throw "Packaged bytes differ from the build: $($file.Name)"
        }
    }
    $buildInfo = Get-Content -Raw -LiteralPath (Join-Path $PayloadPath 'build-info.json') | ConvertFrom-Json
    if ($buildInfo.gitCommit -ne $Commit -or $buildInfo.version -ne $Version -or $buildInfo.dirty) { throw 'Packaged build provenance is invalid.' }
    return $identity
}

Export-ModuleMember -Function Get-SourceIdentity, Get-ReleaseVersion, Get-InstallerProperty, Assert-ArtifactPath, Get-MsiIdentity, Test-InstallerPayload
