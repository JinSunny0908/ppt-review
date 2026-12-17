param(
  [ValidateSet('auto', 'x64', 'x86')]
  [string]$Arch = 'auto',
  [switch]$SkipBuild,
  [switch]$LaunchTray
)

$ErrorActionPreference = 'Stop'

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$distDir = Join-Path $scriptDir 'dist'

# Detect Office bitness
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
  if ($officePlat -eq 'x86') { $Arch = 'x86' }
  elseif ($officePlat -eq 'x64') { $Arch = 'x64' }
  else { $Arch = if ([Environment]::Is64BitOperatingSystem) { 'x64' } else { 'x86' } }
}

if (-not $SkipBuild) {
  & (Join-Path $scriptDir 'build.ps1') -Arch $Arch
  if ($LASTEXITCODE -ne 0) { throw "Build failed" }
}

# Stop existing tray process before overwriting binaries
Get-Process -Name 'ppt-review-tray' -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 200

$version = '0.4.0.0'
$installDir = Join-Path $env:LOCALAPPDATA 'ppt-review\office-addin'
$verDir = Join-Path $installDir $version
New-Item -ItemType Directory -Force -Path $installDir, $verDir | Out-Null

# Best-effort cleanup of older unlocked DLLs / .old backups
Get-ChildItem -Path $installDir -Filter '*.old.*' -Recurse -ErrorAction SilentlyContinue | ForEach-Object {
  try { Remove-Item $_.FullName -Force -ErrorAction Stop } catch {}
}
$legacyRootDll = Join-Path $installDir 'PptReviewRibbonAddin.dll'
if (Test-Path $legacyRootDll) {
  try { Remove-Item $legacyRootDll -Force -ErrorAction Stop } catch {}
}

$trayDst = Join-Path $installDir 'ppt-review-tray.exe'
$dllDst = Join-Path $verDir 'PptReviewRibbonAddin.dll'

Copy-Item (Join-Path $distDir 'ppt-review-tray.exe') $trayDst -Force

# Lock-safe DLL deploy: if PowerPoint is currently holding the exact same version DLL, rename aside first
if (Test-Path $dllDst) {
  try {
    Copy-Item (Join-Path $distDir 'PptReviewRibbonAddin.dll') $dllDst -Force -ErrorAction Stop
  } catch {
    $backup = "$dllDst.old.$([DateTimeOffset]::UtcNow.ToUnixTimeMilliseconds())"
    Move-Item -Path $dllDst -Destination $backup -Force
    Copy-Item (Join-Path $distDir 'PptReviewRibbonAddin.dll') $dllDst -Force
  }
} else {
  Copy-Item (Join-Path $distDir 'PptReviewRibbonAddin.dll') $dllDst -Force
}

# Zero-admin per-user HKCU COM + PowerPoint Add-in registration (correct 64/32-bit view)
$clsid = '{D8F2A914-7B41-4E53-9C10-5E81B4A20301}'
$progId = 'PptReview.OfficeRibbon'
$className = 'PptReview.OfficeAddin.Connect'
$asmName = "PptReviewRibbonAddin, Version=$version, Culture=neutral, PublicKeyToken=null"
$codeBase = ([System.Uri]$dllDst).AbsoluteUri

$regView = if ($Arch -eq 'x86') { [Microsoft.Win32.RegistryView]::Registry32 } else { [Microsoft.Win32.RegistryView]::Registry64 }
$hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $regView)
try {
  # ProgId -> CLSID
  $kProg = $hkcu.CreateSubKey("Software\Classes\$progId")
  $kProg.SetValue('', $className)
  $kProgClsid = $kProg.CreateSubKey('CLSID')
  $kProgClsid.SetValue('', $clsid)
  $kProgClsid.Close(); $kProg.Close()

  # CLSID -> mscoree.dll + CodeBase
  $kClsid = $hkcu.CreateSubKey("Software\Classes\CLSID\$clsid")
  $kClsid.SetValue('', $className)
  $kClsidProg = $kClsid.CreateSubKey('ProgId')
  $kClsidProg.SetValue('', $progId)
  $kClsidProg.Close()

  $kInproc = $kClsid.CreateSubKey('InprocServer32')
  $kInproc.SetValue('', 'mscoree.dll')
  $kInproc.SetValue('ThreadingModel', 'Both')
  $kInproc.SetValue('Class', $className)
  $kInproc.SetValue('Assembly', $asmName)
  $kInproc.SetValue('RuntimeVersion', 'v4.0.30319')
  $kInproc.SetValue('CodeBase', $codeBase)

  foreach ($oldVer in @('0.3.0.0', '0.3.1.0')) {
    try { $kInproc.DeleteSubKeyTree($oldVer, $false) } catch {}
  }
  $kVer = $kInproc.CreateSubKey($version)
  $kVer.SetValue('Class', $className)
  $kVer.SetValue('Assembly', $asmName)
  $kVer.SetValue('RuntimeVersion', 'v4.0.30319')
  $kVer.SetValue('CodeBase', $codeBase)
  $kVer.Close(); $kInproc.Close(); $kClsid.Close()

  # PowerPoint Add-in entry
  $kAddin = $hkcu.CreateSubKey("Software\Microsoft\Office\PowerPoint\Addins\$progId")
  $kAddin.SetValue('FriendlyName', 'PPT Review AI 批注助手')
  $kAddin.SetValue('Description', '在正版 PowerPoint 中提取批注坐标与演讲者备注，随保存自动刷新 .ppt-comments.json 并一键复制给 AI')
  $kAddin.SetValue('LoadBehavior', 3, [Microsoft.Win32.RegistryValueKind]::DWord)
  $kAddin.Close()
} finally {
  $hkcu.Close()
}

Write-Host ""
Write-Host "[OK] Installed PowerPoint Ribbon Add-in & Lightweight Tray Companion!" -ForegroundColor Green
Write-Host "  Office Arch : $Arch (HKCU zero-admin registration)"
Write-Host "  Tray Daemon : $trayDst"
Write-Host "  Ribbon DLL  : $dllDst"
Write-Host "  Ribbon Tab  : 开始 (TabHome) & 审阅 (TabReview) -> 分组「AI 审阅」"
if (Get-Process -Name 'POWERPNT' -ErrorAction SilentlyContinue) {
  Write-Host "  Note        : 检测到 PowerPoint 正在运行，已无锁部署 v$version；重启 PowerPoint 后新版菜单生效。" -ForegroundColor Yellow
}

if ($LaunchTray) {
  Start-Process -FilePath $trayDst
  Write-Host "  Status      : Tray daemon launched in system tray."
}
