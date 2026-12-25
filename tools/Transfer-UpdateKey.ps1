#requires -Version 7.4
# See docs/signing-key.md. Only the encrypted .p8 file travels between PCs.
[CmdletBinding()]
param(
    [Parameter(Mandatory, Position=0)]
    [ValidateSet('Export','Import','Verify')]
    [string]$Mode
)
$ErrorActionPreference = 'Stop'
if (!$IsWindows) { throw 'Windows is required for DPAPI.' }
$root = Split-Path -Parent $PSScriptRoot
$publicPath = Join-Path $root 'src\MasterPptHelper\UpdatePublicKey.xml'
$publicXml = [IO.File]::ReadAllText($publicPath).Trim()
$work = Join-Path $root '.codex-work'
$localPath = Join-Path $work 'signing\update-key.dpapi'
$portablePath = Join-Path $work 'update-key.p8'
if ($Mode -eq 'Import' -and (Test-Path -LiteralPath $localPath)) {
    throw 'A local key already exists. Run Verify. No file was changed.'
}
if ($Mode -eq 'Export' -and (Test-Path -LiteralPath $portablePath)) {
    throw 'update-key.p8 already exists. Move it to a safe location before exporting again.'
}
if ($Mode -eq 'Import' -and !(Test-Path -LiteralPath $portablePath -PathType Leaf)) {
    throw "Copy the encrypted backup to $portablePath before importing."
}
if ($Mode -ne 'Import' -and !(Test-Path -LiteralPath $localPath -PathType Leaf)) {
    throw "No local key at $localPath. Import the encrypted backup first."
}

# Use the .NET span-based PKCS#8 APIs without creating a managed password string.
if (-not ('MasterPptKeyTransfer' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Security;
using System.Security.Cryptography;
using System.Runtime.InteropServices;
public static class MasterPptKeyTransfer {
    static char[] Chars(SecureString password) {
        IntPtr ptr = Marshal.SecureStringToGlobalAllocUnicode(password);
        try {
            char[] chars = new char[password.Length];
            Marshal.Copy(ptr, chars, 0, chars.Length);
            return chars;
        } finally { Marshal.ZeroFreeGlobalAllocUnicode(ptr); }
    }
    public static byte[] Export(RSA rsa, SecureString password) {
        char[] chars = Chars(password);
        try {
            return rsa.ExportEncryptedPkcs8PrivateKey(chars,
                new PbeParameters(PbeEncryptionAlgorithm.Aes256Cbc, HashAlgorithmName.SHA256, 600000));
        } finally { Array.Clear(chars); }
    }
    public static void Import(RSA rsa, byte[] data, SecureString password) {
        char[] chars = Chars(password);
        try {
            rsa.ImportEncryptedPkcs8PrivateKey(chars, data, out int used);
            if (used != data.Length) throw new CryptographicException("Unexpected trailing data.");
        } finally { Array.Clear(chars); }
    }
}
'@
}

function Write-NewKeyFile([string]$Path, [byte[]]$Data) {
    $stream = [IO.File]::Open($Path, 'CreateNew', 'Write', 'None')
    try { $stream.Write($Data, 0, $Data.Length) } finally { $stream.Dispose() }
}

function Assert-SigningKey([Security.Cryptography.RSA]$Key) {
    if ($Key.ToXmlString($false) -cne $publicXml) { throw 'Signing key mismatch.' }
    $verifier = [Security.Cryptography.RSA]::Create()
    try {
        $verifier.FromXmlString($publicXml)
        $challenge = [Security.Cryptography.RandomNumberGenerator]::GetBytes(32)
        $hash = [Security.Cryptography.HashAlgorithmName]::SHA256
        $padding = [Security.Cryptography.RSASignaturePadding]::Pkcs1
        $sig = $Key.SignData($challenge, $hash, $padding)
        if (!$verifier.VerifyData($challenge, $sig, $hash, $padding)) {
            throw 'Signature verification failed.'
        }
    } finally { $verifier.Dispose() }
}

function Read-LocalKey([Security.Cryptography.RSA]$Key, [byte[]]$Blob) {
    $plain = [Security.Cryptography.ProtectedData]::Unprotect($Blob, $null, 'CurrentUser')
    try { $Key.FromXmlString([Text.Encoding]::UTF8.GetString($plain)) }
    finally { [Array]::Clear($plain) }
    Assert-SigningKey $Key
}

$rsa = [Security.Cryptography.RSA]::Create()
$check = [Security.Cryptography.RSACryptoServiceProvider]::new()
$check.PersistKeyInCsp = $false
$password = $confirmation = $null
try {
    if ($Mode -eq 'Import') {
        $data = [IO.File]::ReadAllBytes($portablePath)
        $password = Read-Host 'Backup passphrase' -AsSecureString
        [MasterPptKeyTransfer]::Import($rsa, $data, $password)
        Assert-SigningKey $rsa
        $plain = [Text.Encoding]::UTF8.GetBytes($rsa.ToXmlString($true))
        try { $blob = [Security.Cryptography.ProtectedData]::Protect($plain, $null, 'CurrentUser') }
        finally { [Array]::Clear($plain) }
        Read-LocalKey $check $blob
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($localPath))
        Write-NewKeyFile $localPath $blob
        Write-Output "Imported and verified: $localPath"
    } elseif ($Mode -eq 'Export') {
        Read-LocalKey $rsa ([IO.File]::ReadAllBytes($localPath))
        $minimumLength = 10
        $password = Read-Host "New random backup passphrase ($minimumLength+ characters)" -AsSecureString
        if ($password.Length -lt $minimumLength) { throw "Use at least $minimumLength characters." }
        $confirmation = Read-Host 'Repeat passphrase' -AsSecureString
        $data = [MasterPptKeyTransfer]::Export($rsa, $password)
        [MasterPptKeyTransfer]::Import($check, $data, $confirmation)
        Assert-SigningKey $check
        Write-NewKeyFile $portablePath $data
        Write-Output "Exported and verified: $portablePath"
    } else {
        Read-LocalKey $check ([IO.File]::ReadAllBytes($localPath))
        Write-Output 'Verified: local DPAPI key matches UpdatePublicKey.xml and passed the signing test.'
    }
} finally {
    if ($password) { $password.Dispose() }
    if ($confirmation) { $confirmation.Dispose() }
    $rsa.Dispose()
    $check.Dispose()
}
