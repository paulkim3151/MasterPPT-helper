[CmdletBinding()]
param(
    [switch]$Tests,
    [ValidateSet('dev','beta','rc','stable')][string]$Channel='dev',
    [ValidateRange(1,2147483647)][int]$Sequence=1,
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
    $versionFile=Join-Path $tempDir 'BuildInfo.g.cs'
    $version=& "$PSScriptRoot\tools\Write-Version.ps1" -OutputFile $versionFile -Channel $Channel -Sequence $Sequence
    # WPF resolves pack URIs through <assembly>.g.resources, with lowercase keys.
    $fonts = Join-Path $tempDir 'fonts.resources'
    $writer = [System.Resources.ResourceWriter]::new($fonts)
    try {
        foreach ($weight in 'Regular','SemiBold','Bold') {
            $name = "Pretendard-$weight.ttf"
            $writer.AddResource("fonts/$($name.ToLowerInvariant())", [IO.File]::OpenRead("$src\Fonts\$name"), $true)
        }
    } finally { $writer.Dispose() }
    $argsForBuild = @('/nologo','/optimize+','/codepage:65001','/warn:4',
        '/r:System.IO.Compression.dll','/r:System.Xml.Linq.dll','/r:System.Runtime.Serialization.dll','/r:System.Xaml.dll','/r:System.Security.dll',
        "/resource:$src\UpdatePublicKey.xml,UpdatePublicKey.xml",
        "/r:$fx\WPF\PresentationFramework.dll","/r:$fx\WPF\WindowsBase.dll","/r:$fx\WPF\PresentationCore.dll",
        "/resource:$src\Window.xaml,Window.xaml", "/resource:$src\Fonts\LICENSE.txt,Pretendard.LICENSE.txt")
    $sources = @((Get-ChildItem -LiteralPath $src -Filter '*.cs' -File).FullName)
    $sources += $versionFile
    $app = Join-Path $releaseDir 'MasterPPT.Helper.exe'
    & $compiler @argsForBuild "/resource:$fonts,MasterPPT.Helper.g.resources" /platform:anycpu /target:winexe "/win32icon:$src\Helper.ico" "/out:$app" @sources
    if ($LASTEXITCODE -ne 0) { throw 'Application build failed.' }
    if (([Diagnostics.FileVersionInfo]::GetVersionInfo($app).ProductVersion.Split('+')[0]) -cne $version) {throw 'Version mismatch.'}
    Write-Output "Built $app v$version"
    if ($Tests) {
        $testSources = @((Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'tests') -Filter '*.cs' -File).FullName)
        $testDir = $tempDir
        if ($TestPlatform -ne 'anycpu') {
            $testDir = Join-Path $tempDir $TestPlatform
            New-Item -ItemType Directory -Force -Path $testDir | Out-Null
        }
        $runner = Join-Path $testDir 'HelperTests.exe'
        & $compiler @argsForBuild "/resource:$fonts,HelperTests.g.resources" "/platform:$TestPlatform" /target:exe /main:MasterPptHelper.Tests "/out:$runner" @sources @testSources
        if ($LASTEXITCODE -ne 0) { throw 'Test build failed.' }
        Write-Output "Built $runner"
    }
} finally {
    $env:TEMP = $oldTemp
    $env:TMP = $oldTmp
}
