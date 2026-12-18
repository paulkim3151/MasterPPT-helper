param(
    [Parameter(Mandatory)][string]$OutputFile,
    [ValidateSet('dev','beta','rc','stable')][string]$Channel='dev',
    [ValidateRange(1,2147483647)][int]$Sequence=1
)
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot
$base=[IO.File]::ReadAllText((Join-Path $root 'VERSION')).Trim()
if ($base -cnotmatch '^(0|[1-9][0-9]{0,4})\.(0|[1-9][0-9]{0,4})\.(0|[1-9][0-9]{0,4})$' -or
    ($base.Split('.') | Where-Object { [int]$_ -gt 65534 })) { throw 'Invalid VERSION (major.minor.patch).' }
$commit='local'
$count=0
if ((Get-Command git -ErrorAction SilentlyContinue) -and (Test-Path (Join-Path $root '.git'))) {
    $head=git -C $root rev-parse --short=12 HEAD
    if ($LASTEXITCODE -ne 0 -or $head -cnotmatch '^[0-9a-f]{12,40}$') {throw 'Cannot read git HEAD.'}
    $commit=$head
    $count=[int](git -C $root rev-list --count HEAD)
    if (git -C $root status --porcelain) { $commit+='-dirty' }
}
$Channel=$Channel.ToLowerInvariant()
$version=switch ($Channel) {
    'stable' { $base }
    'dev' { "$base-dev.$count" }
    default { "$base-$Channel.$Sequence" }
}
$built=[DateTime]::UtcNow.ToString("yyyy-MM-dd HH:mm 'UTC'",[Globalization.CultureInfo]::InvariantCulture)
$source=@"
using System.Reflection;
[assembly: AssemblyVersion("$base.0")]
[assembly: AssemblyFileVersion("$base.0")]
[assembly: AssemblyInformationalVersion("$version+$commit")]
namespace MasterPptHelper {
    internal static class BuildInfo {
        public const string Version="$version", Commit="$commit", Channel="$Channel", Built="$built";
        public static string Description { get { return "MasterPPT Helper v"+Version+"  /  "+Commit+"  /  "+Built; } }
    }
}
"@
[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($OutputFile)) | Out-Null
[IO.File]::WriteAllText($OutputFile,$source)
Write-Output $version
