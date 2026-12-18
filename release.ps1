[CmdletBinding()]
param(
    [ValidateSet('stable','beta','rc')][string]$Channel='stable',
    [ValidateRange(1,2147483647)][int]$Sequence=1,
    [string]$NotesKo,
    [string]$NotesEn,
    [switch]$Publish
)
$ErrorActionPreference='Stop'
Set-Location -LiteralPath $PSScriptRoot
$Channel=$Channel.ToLowerInvariant()
$stable=$Channel -eq 'stable'
$base=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'VERSION')).Trim()
$version=if ($stable) {$base} else {"$base-$Channel.$Sequence"}
$tag="v$version"
$repo='paulkim3151/MasterPPT-helper'
$api="https://api.github.com/repos/$repo"
$head=git rev-parse HEAD
if ($LASTEXITCODE -ne 0) {throw 'Missing git HEAD.'}
function Assert-ReleaseSource {
    $changes=git status --porcelain
    if ($LASTEXITCODE -ne 0 -or $changes -or (git rev-parse HEAD) -ne $head) {throw 'Commit changes before releasing.'}
}
if ($Publish -or $stable) {Assert-ReleaseSource}
if (!$NotesKo) {
    $history=[IO.File]::ReadAllText((Join-Path $PSScriptRoot 'CHANGELOG.md'))
    $section=$history -split '(?m)^## ' | Where-Object { $_.StartsWith("$base"+[char]10) -or $_.StartsWith("$base"+[char]13) } | Select-Object -First 1
    if (!$section) {throw 'Add a CHANGELOG.md section or specify -NotesKo.'}
    $NotesKo=$section.Substring($base.Length).Trim()
}
if (!$NotesEn) {$NotesEn="MasterPPT Helper $tag"}
if ($Publish) {
    $remote=git ls-remote "https://github.com/$repo.git" refs/heads/main "refs/tags/$tag"
    if ($LASTEXITCODE -ne 0 -or @($remote).Count -ne 1 -or $remote -notmatch "^$head\s+refs/heads/main$" -or (git tag --list $tag)) {
        throw 'Push HEAD to main first and use a new release tag.'
    }
}
& "$PSScriptRoot\build.ps1" -Tests -Channel $Channel -Sequence $Sequence
foreach ($suite in '--updates','--compat') {
    & "$PSScriptRoot\.codex-work\build\HelperTests.exe" $suite
    if ($LASTEXITCODE -ne 0) {throw "Failed: $suite"}
}
$exe='MasterPPT.Helper.exe'
$path=Join-Path $PSScriptRoot ".codex-work\release\$exe"
$product=[Diagnostics.FileVersionInfo]::GetVersionInfo($path).ProductVersion
if ($product.Split('+')[0] -cne $version) {throw 'Wrong product version.'}
if ($Publish -and $product.EndsWith('-dirty')) {throw 'Dirty binary.'}
$out=Join-Path $PSScriptRoot ".codex-work\release\archive\$tag"
if ($product.EndsWith('-dirty')) {$out=Join-Path $PSScriptRoot ".codex-work\test-releases\$tag"}
New-Item -ItemType Directory -Force -Path $out | Out-Null
Copy-Item -LiteralPath $path -Destination $out -Force
$copy=Join-Path $out $exe
$info=[ordered]@{version=$version;channel=$Channel;publishedAt=[DateTime]::UtcNow.ToString('yyyy-MM-dd')
    size=(Get-Item $copy).Length;sha256=(Get-FileHash -LiteralPath $copy -Algorithm SHA256).Hash
    ko=$NotesKo;en=$NotesEn;commit=$head}
$bytes=[Text.Encoding]::UTF8.GetBytes(($info | ConvertTo-Json -Compress))
if ($bytes.Length -gt 65536 -or $info.size -gt 64MB) {throw 'Release exceeds updater limits.'}
Add-Type -AssemblyName System.Security
$private=Join-Path $PSScriptRoot '.codex-work\signing\update-key.dpapi'
$encrypted=[IO.File]::ReadAllBytes($private)
$rsa=[Security.Cryptography.RSACryptoServiceProvider]::new()
$rsa.PersistKeyInCsp=$false
try {
    $plain=[Security.Cryptography.ProtectedData]::Unprotect($encrypted,$null,'CurrentUser')
    $rsa.FromXmlString([Text.Encoding]::UTF8.GetString($plain))
    if ($rsa.ToXmlString($false) -cne [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'src\MasterPptHelper\UpdatePublicKey.xml')).Trim()) {
        throw 'Signing key mismatch.'
    }
    $signature=$rsa.SignData($bytes,[Security.Cryptography.HashAlgorithmName]::SHA256,[Security.Cryptography.RSASignaturePadding]::Pkcs1)
} finally {
    if ($plain) {[Array]::Clear($plain,0,$plain.Length)}
    $rsa.Dispose()
}
[IO.File]::WriteAllBytes((Join-Path $out 'latest.json'),$bytes)
[IO.File]::WriteAllBytes((Join-Path $out 'latest.json.sig'),$signature)
& "$PSScriptRoot\.codex-work\build\HelperTests.exe" --package $out
if ($LASTEXITCODE -ne 0) {throw 'Package verification failed.'}
Write-Output "Signed $out"
if (!$Publish) {return}

# Only an explicit -Publish contacts GitHub. Upload all three assets to a draft first.
Assert-ReleaseSource
$env:GIT_TERMINAL_PROMPT='0'
$credential=@('protocol=https','host=github.com','username=paulkim3151','') | git credential fill | ConvertFrom-StringData
if ($LASTEXITCODE -ne 0 -or !$credential.password) {throw 'Missing GitHub credentials.'}
$headers=@{Authorization="Bearer $($credential.password)";Accept='application/vnd.github+json';'User-Agent'='MasterPPT-Helper-Release'}
function Send-ReleaseJson($method,$url,$data) {
    $payload=[Text.Encoding]::UTF8.GetBytes(($data | ConvertTo-Json -Compress))
    Invoke-RestMethod -Method $method -Uri $url -Headers $headers -ContentType 'application/json' -Body $payload
}
$draft=Send-ReleaseJson Post "$api/releases" @{tag_name=$tag;target_commitish=$head;name=$tag;draft=$true;prerelease=(!$stable);body=$NotesKo}
Write-Output "Draft $($draft.id)"
foreach ($file in $exe,'latest.json','latest.json.sig') {
    $uri="https://uploads.github.com/repos/$repo/releases/$($draft.id)/assets?name=$file"
    $asset=Invoke-RestMethod -Method Post -Uri $uri -Headers $headers -InFile (Join-Path $out $file) -ContentType 'application/octet-stream'
    if ($asset.state -ne 'uploaded' -or $asset.size -ne (Get-Item (Join-Path $out $file)).Length) {throw "Upload failed: $file"}
}
$final=Send-ReleaseJson Patch "$api/releases/$($draft.id)" @{draft=$false;make_latest=$stable.ToString().ToLowerInvariant()}
Write-Output $final.html_url
