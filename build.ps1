[CmdletBinding()]
param(
    [switch]$Tests,
    [ValidateSet('anycpu','x86','x64')][string]$TestPlatform = 'anycpu'
)
$ErrorActionPreference = 'Stop'
$work = Join-Path $PSScriptRoot '.codex-work'
$tempDir = Join-Path $work 'build'
$releaseDir = Join-Path $work 'release'
$src = Join-Path $PSScriptRoot 'src\MasterPptHelper'
$fx = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
if (-not (Test-Path -LiteralPath "$fx\csc.exe")) { $fx = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319' }
$compiler = Join-Path $fx 'csc.exe'
if (-not (Test-Path -LiteralPath $compiler)) { throw 'The .NET Framework C# compiler is missing.' }
New-Item -ItemType Directory -Force -Path $tempDir,$releaseDir | Out-Null
$oldTemp = $env:TEMP
$oldTmp = $env:TMP
try {
    $env:TEMP = $tempDir
    $env:TMP = $tempDir
    $argsForBuild = @('/nologo','/optimize+','/codepage:65001','/warn:4',
        '/r:System.IO.Compression.dll','/r:System.Xml.Linq.dll','/r:System.Runtime.Serialization.dll','/r:System.Xaml.dll',
        "/r:$fx\WPF\PresentationFramework.dll","/r:$fx\WPF\WindowsBase.dll","/r:$fx\WPF\PresentationCore.dll",
        "/resource:$src\Window.xaml,Window.xaml")
    $sources = @((Get-ChildItem -LiteralPath $src -Filter '*.cs' -File).FullName)
    $app = Join-Path $releaseDir 'MasterPPT.Helper.exe'
    & $compiler @argsForBuild /platform:anycpu /target:winexe "/win32icon:$src\Helper.ico" "/out:$app" @sources
    if ($LASTEXITCODE -ne 0) { throw 'Application build failed.' }
    Write-Output "Built $app"
    if ($Tests) {
        $testSources = @((Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'tests') -Filter '*.cs' -File).FullName)
        $testDir = $tempDir
        if ($TestPlatform -ne 'anycpu') {
            $testDir = Join-Path $tempDir $TestPlatform
            New-Item -ItemType Directory -Force -Path $testDir | Out-Null
        }
        $runner = Join-Path $testDir 'HelperTests.exe'
        & $compiler @argsForBuild "/platform:$TestPlatform" /target:exe /main:MasterPptHelper.Tests "/out:$runner" @sources @testSources
        if ($LASTEXITCODE -ne 0) { throw 'Test build failed.' }
        Write-Output "Built $runner"
    }
} finally {
    $env:TEMP = $oldTemp
    $env:TMP = $oldTmp
}
