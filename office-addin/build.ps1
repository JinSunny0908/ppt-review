param(
  [ValidateSet('auto', 'x64', 'x86')]
  [string]$Arch = 'auto'
)

$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$rootDir = Split-Path -Parent $scriptDir
$distDir = Join-Path $scriptDir 'dist'
New-Item -ItemType Directory -Force -Path $distDir | Out-Null

# Auto-detect installed Microsoft Office bitness
if ($Arch -eq 'auto') {
  $officePlat = $null
  foreach ($regPath in @(
    'HKLM:\Software\Microsoft\Office\ClickToRun\Configuration',
    'HKLM:\Software\WOW6432Node\Microsoft\Office\ClickToRun\Configuration'
  )) {
    try {
      $p = (Get-ItemProperty -Path $regPath -Name Platform -ErrorAction SilentlyContinue).Platform
      if ($p) { $officePlat = $p; break }
    } catch {}
  }
  if ($officePlat -eq 'x86') {
    $Arch = 'x86'
  } elseif ($officePlat -eq 'x64') {
    $Arch = 'x64'
  } else {
    $Arch = if ([Environment]::Is64BitOperatingSystem) { 'x64' } else { 'x86' }
  }
}

$csc64 = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$csc86 = 'C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe'
$csc = if ($Arch -eq 'x64' -and (Test-Path $csc64)) { $csc64 } else { $csc86 }
if (-not (Test-Path $csc)) {
  throw "C# compiler not found (.NET Framework 4.x required): $csc"
}

$extractorCs = Join-Path $scriptDir 'PptNotesExtractor.cs'
$trayCs = Join-Path $scriptDir 'PptReviewTray.cs'
$ribbonCs = Join-Path $scriptDir 'PptReviewRibbonAddin.cs'
$iconPath = Join-Path $rootDir 'installer-win\app.ico'

$trayOut = Join-Path $distDir 'ppt-review-tray.exe'
$ribbonOut = Join-Path $distDir 'PptReviewRibbonAddin.dll'

# 1. Build lightweight system-tray daemon (.exe)
$trayArgs = @(
  '/nologo',
  '/target:winexe',
  '/optimize+',
  '/platform:anycpu',
  "/out:$trayOut",
  '/r:System.dll',
  '/r:System.Core.dll',
  '/r:System.Drawing.dll',
  '/r:System.Windows.Forms.dll',
  '/r:System.Xml.dll',
  '/r:System.Xml.Linq.dll',
  '/r:System.IO.Compression.dll',
  '/r:System.IO.Compression.FileSystem.dll',
  '/r:System.Web.Extensions.dll',
  '/r:Microsoft.CSharp.dll'
)
if (Test-Path $iconPath) {
  $trayArgs += "/win32icon:$iconPath"
}
$trayArgs += @($extractorCs, $trayCs)

& $csc @trayArgs
if ($LASTEXITCODE -ne 0) {
  throw "Failed to compile ppt-review-tray.exe (exit $LASTEXITCODE)"
}

# 2. Build native PowerPoint Ribbon COM Add-in (.dll matching Office bitness)
$ribbonPlatform = if ($Arch -eq 'x86') { 'x86' } else { 'x64' }
$ribbonArgs = @(
  '/nologo',
  '/target:library',
  '/optimize+',
  "/platform:$ribbonPlatform",
  "/out:$ribbonOut",
  '/r:System.dll',
  '/r:System.Core.dll',
  '/r:System.Drawing.dll',
  '/r:System.Windows.Forms.dll',
  '/r:System.Xml.dll',
  '/r:System.Xml.Linq.dll',
  '/r:System.IO.Compression.dll',
  '/r:System.IO.Compression.FileSystem.dll',
  '/r:System.Web.Extensions.dll',
  '/r:Microsoft.CSharp.dll',
  $extractorCs,
  $ribbonCs
)

& $csc @ribbonArgs
if ($LASTEXITCODE -ne 0) {
  throw "Failed to compile PptReviewRibbonAddin.dll (exit $LASTEXITCODE)"
}

$traySize = [Math]::Round((Get-Item $trayOut).Length / 1KB, 1)
$dllSize = [Math]::Round((Get-Item $ribbonOut).Length / 1KB, 1)

Write-Host "[OK] Built Office Companion ($Arch):" -ForegroundColor Green
Write-Host "  Tray Daemon  : $trayOut (${traySize} KB)"
Write-Host "  Ribbon Addin : $ribbonOut (${dllSize} KB, platform=$ribbonPlatform)"
