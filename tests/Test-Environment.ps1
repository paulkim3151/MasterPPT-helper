# Read-only Windows PowerShell 5.1 check. Does not start Office or read document contents.
[CmdletBinding()]
param([string]$HelperPath)

$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop') {
    throw 'Run with Windows PowerShell (powershell.exe), not PowerShell Core.'
}

$view = [Microsoft.Win32.RegistryView]::Registry32
$machine = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine,$view)
try {
    $framework = $machine.OpenSubKey('SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full')
    $release = if ($framework) { [int]$framework.GetValue('Release',0) } else { 0 }
} finally {
    if ($framework) { $framework.Dispose() }
    $machine.Dispose()
}
$os = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
$info = [ordered]@{
    WindowsBuild = $os.CurrentBuild
    Windows64Bit = [Environment]::Is64BitOperatingSystem
    ClientBits = [IntPtr]::Size * 8
    FrameworkRelease = $release
    Framework48OrLater = $release -ge 528040
    Wpf = 'Unavailable'
    Pretendard = 'Unknown'
    PowerPointClass = 'Not registered in this client'
    ActivePowerPoint = 'No accessible active object'
    Presentations = $null
    SlideShows = $null
}
try {
    Add-Type -AssemblyName PresentationFramework
    $info.Wpf = 'Available'
    $info.Pretendard = [bool]([Windows.Media.Fonts]::SystemFontFamilies |
        Where-Object { $_.Source -eq 'Pretendard' } | Select-Object -First 1)
} catch { $info.Wpf = $_.Exception.GetBaseException().GetType().Name }

try {
    $officeType = [type]::GetTypeFromProgID('PowerPoint.Application',$false)
    if ($officeType) {
        $info.PowerPointClass = $officeType.GUID.ToString()
        $office = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
        $info.ActivePowerPoint = [string]$office.Version + ' build ' + [string]$office.Build
        $info.Presentations = $office.Presentations.Count
        $info.SlideShows = $office.SlideShowWindows.Count
    }
} catch {
    $info.OfficeProbeError = '0x{0:X8}' -f $_.Exception.GetBaseException().HResult
}

if ($HelperPath) {
    # Reflection-only load avoids invoking the entry point or starting a window.
    $file = (Get-Item -LiteralPath $HelperPath).FullName
    $asm = [Reflection.Assembly]::ReflectionOnlyLoadFrom($file)
    $kind = [Reflection.PortableExecutableKinds]0
    $arch = [Reflection.ImageFileMachine]::I386
    $asm.ManifestModule.GetPEKind([ref]$kind,[ref]$arch)
    $info.HelperVersion = [Diagnostics.FileVersionInfo]::GetVersionInfo($file).ProductVersion
    $info.HelperPE = "$arch $kind"
    $info.EmbeddedUI = $asm.GetManifestResourceNames() -contains 'Window.xaml'
    $info.AssemblyReferences = ($asm.GetReferencedAssemblies().Name | Sort-Object) -join ', '
}
[pscustomobject]$info
