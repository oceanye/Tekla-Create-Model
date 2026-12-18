param(
    [string]$TeklaApiPath = 'C:/Program Files/Tekla Structures/2016/nt/bin/plugins'
)
$ErrorActionPreference = 'Stop'
$repositoryRoot = Split-Path -Parent $PSScriptRoot
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Installer/vswhere.exe'
$compiler = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild/**/Bin/Roslyn/csc.exe' | Select-Object -First 1
if (-not $compiler) { throw 'Install Visual Studio MSBuild and the .NET desktop development tools.' }
$testOutput = Join-Path $PSScriptRoot 'bin'
New-Item -ItemType Directory -Path $testOutput -Force | Out-Null
foreach ($library in @('Tekla.Structures.dll', 'Tekla.Structures.Model.dll', 'Tekla.Structures.Geometry3d.Compatibility.dll')) {
    Copy-Item -LiteralPath (Join-Path $TeklaApiPath $library) -Destination $testOutput -Force
}
$testExe = Join-Path $testOutput 'ReviewTests.exe'
$compilerArguments = @(
    '/nologo', '/target:exe', '/platform:x64', "/out:$testExe",
    '/reference:System.Xml.Linq.dll', '/reference:System.Xml.dll',
    "/reference:$TeklaApiPath/Tekla.Structures.dll",
    "/reference:$TeklaApiPath/Tekla.Structures.Model.dll",
    "/reference:$TeklaApiPath/Tekla.Structures.Geometry3d.Compatibility.dll",
    (Join-Path $repositoryRoot 'CreateModuel/TrialPeriod.cs'),
    (Join-Path $repositoryRoot 'CreateModuel/PecRebarOptions.cs'),
    (Join-Path $repositoryRoot 'CreateModuel/PecRebarBuilder.cs'),
    (Join-Path $PSScriptRoot 'ReviewTests.cs')
)
& $compiler @compilerArguments
if ($LASTEXITCODE -ne 0) { throw "Test compilation failed: $LASTEXITCODE" }
& $testExe $repositoryRoot
if ($LASTEXITCODE -ne 0) { throw "Regression tests failed: $LASTEXITCODE" }
