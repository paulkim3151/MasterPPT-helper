# Run only to bootstrap a new trust root. Never silently rotate an installed key.
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$public = Join-Path $root 'src\MasterPptHelper\UpdatePublicKey.xml'
$dir = Join-Path $root '.codex-work\signing'
$private = Join-Path $dir 'update-key.dpapi'
if ((Test-Path $public) -or (Test-Path $private)) { throw 'Update key already exists.' }
Add-Type -AssemblyName System.Security
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$rsa = [Security.Cryptography.RSACryptoServiceProvider]::new(3072)
$rsa.PersistKeyInCsp = $false
try {
    $bytes = [Text.Encoding]::UTF8.GetBytes($rsa.ToXmlString($true))
    $encrypted = [Security.Cryptography.ProtectedData]::Protect($bytes,$null,'CurrentUser')
    [IO.File]::WriteAllBytes($private,$encrypted)
    [IO.File]::WriteAllText($public,$rsa.ToXmlString($false))
} finally {
    if ($bytes) { [Array]::Clear($bytes,0,$bytes.Length) }
    $rsa.Dispose()
}
