$ErrorActionPreference = 'Stop'
$repositoryRoot = Split-Path -Parent $PSScriptRoot
$applicationOutput = Join-Path $repositoryRoot 'CreateModuel/bin/Release'
$testOutput = Join-Path $PSScriptRoot 'bin/dependency-smoke'
New-Item -ItemType Directory -Path $testOutput -Force | Out-Null
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Installer/vswhere.exe'
$compiler = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild/**/Bin/Roslyn/csc.exe' | Select-Object -First 1
if (-not $compiler) { throw 'Visual Studio C# compiler not found.' }
$libraries = @('NPOI.dll', 'NPOI.OOXML.dll', 'NPOI.OpenXml4Net.dll', 'NPOI.OpenXmlFormats.dll',
    'BouncyCastle.Crypto.dll', 'ICSharpCode.SharpZipLib.dll', 'System.Data.SQLite.dll')
$compilerArguments = @('/nologo', '/target:exe', '/platform:x64', '/reference:System.Data.dll',
    "/out:$testOutput/DependencySmoke.exe", (Join-Path $PSScriptRoot 'DependencySmoke.cs'))
foreach ($library in $libraries) {
    $libraryPath = Join-Path $applicationOutput $library
    Copy-Item -LiteralPath $libraryPath -Destination $testOutput -Force
    $compilerArguments += "/reference:$libraryPath"
}
Copy-Item -LiteralPath (Join-Path $applicationOutput 'CreateModuel.exe.config') -Destination (Join-Path $testOutput 'DependencySmoke.exe.config') -Force
& $compiler @compilerArguments
if ($LASTEXITCODE -ne 0) { throw "Dependency smoke compilation failed: $LASTEXITCODE" }
& (Join-Path $testOutput 'DependencySmoke.exe')
if ($LASTEXITCODE -ne 0) { throw "Dependency smoke tests failed: $LASTEXITCODE" }
