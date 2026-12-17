param(
  [switch]$IncludeOfficeCli = $true,
  [string]$OutExe = ""
)

$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$instDir = $PSScriptRoot
$releaseDir = Join-Path $root "release"
$stageDir = Join-Path $releaseDir "_payload_stage"
$payloadZip = Join-Path $releaseDir "_payload.zip"
$wv2x86Dir = Join-Path $root "vendor\webview2-x86"
$iconPath = Join-Path $instDir "app.ico"

if (-not $OutExe) {
  $OutExe = Join-Path $releaseDir "ppt-review-setup-x86.exe"
}

$cscX86 = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if (-not (Test-Path $cscX86)) {
  throw "找不到 32 位 .NET Framework 编译器 (x86): $cscX86"
}

New-Item -ItemType Directory -Force $releaseDir, $wv2x86Dir | Out-Null

# 1. Generate Apple-style multi-res app icon
& powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $instDir "make-icon.ps1") -OutPath $iconPath
if ($LASTEXITCODE -ne 0) { throw "生成图标失败" }

# 2. Ensure x86 WebView2 DLLs exist
function Ensure-X86Dll($name, [bool]$mustBeX86) {
  $local = Join-Path $wv2x86Dir $name
  if (Test-Path $local) { return $local }
  $roots = @(
    (Join-Path $root "vendor\webview2"),
    "C:\Program Files (x86)",
    "C:\Program Files"
  ) | Where-Object { Test-Path $_ }
  foreach ($sr in $roots) {
    $candidates = Get-ChildItem $sr -Recurse -Depth 5 -Filter $name -ErrorAction SilentlyContinue
    foreach ($c in $candidates) {
      if ($mustBeX86) {
        $b = [System.IO.File]::ReadAllBytes($c.FullName)
        $pe = [BitConverter]::ToInt32($b, 0x3C)
        $machine = [BitConverter]::ToUInt16($b, $pe + 4)
        if ($machine -ne 0x014c) { continue }
      }
      Copy-Item $c.FullName $local -Force
      return $local
    }
  }
  throw "未找到 x86 依赖: $name"
}

$coreDll = Ensure-X86Dll "Microsoft.Web.WebView2.Core.dll" $false
$wfDll = Ensure-X86Dll "Microsoft.Web.WebView2.WinForms.dll" $false
$loaderX86 = Ensure-X86Dll "WebView2Loader.dll" $true

# 3. Stage payload directory cleanly
if (Test-Path $stageDir) { Remove-Item $stageDir -Recurse -Force }
New-Item -ItemType Directory -Force $stageDir | Out-Null

foreach ($sub in @("core", "ui", "cli", "mcp", "orca-plugin", "scripts")) {
  Copy-Item (Join-Path $root $sub) (Join-Path $stageDir $sub) -Recurse -Force
}
# Include lightweight Office PowerPoint Ribbon Add-in & Tray Companion source/installers
$officeStage = Join-Path $stageDir "office-addin"
New-Item -ItemType Directory -Force -Path $officeStage | Out-Null
Get-ChildItem (Join-Path $root "office-addin") -File | ForEach-Object {
  Copy-Item $_.FullName $officeStage -Force
}
Copy-Item (Join-Path $root "package.json") $stageDir -Force
Copy-Item (Join-Path $root "README.md") $stageDir -Force
Copy-Item (Join-Path $root "README.en.md") $stageDir -Force
Copy-Item (Join-Path $root "LICENSE") $stageDir -Force
Copy-Item $iconPath (Join-Path $stageDir "app.ico") -Force

# 4. Compile Win x86 WebView2 desktop host inside staged payload
$hostDist = Join-Path $stageDir "host-win\dist"
New-Item -ItemType Directory -Force $hostDist | Out-Null
Copy-Item $coreDll $hostDist -Force
Copy-Item $wfDll $hostDist -Force
Copy-Item $loaderX86 $hostDist -Force

$hostExeOut = Join-Path $hostDist "ppt-review-host.exe"
$hostSrc = Join-Path $root "host-win\Program.cs"
& $cscX86 `
  /nologo `
  /target:winexe `
  /platform:x86 `
  /optimize+ `
  "/win32icon:$iconPath" `
  "/out:$hostExeOut" `
  /reference:System.dll `
  /reference:System.Drawing.dll `
  /reference:System.Windows.Forms.dll `
  "/reference:$coreDll" `
  "/reference:$wfDll" `
  "$hostSrc"
if ($LASTEXITCODE -ne 0) { throw "编译 x86 WebView2 宿主失败" }

# 5. Compile Win x86 zero-console desktop launcher ("PPT Review.exe")
$launcherOut = Join-Path $stageDir "PPT Review.exe"
$launcherSrc = Join-Path $instDir "LauncherProgram.cs"
& $cscX86 `
  /nologo `
  /target:winexe `
  /platform:x86 `
  /optimize+ `
  "/win32icon:$iconPath" `
  "/out:$launcherOut" `
  /reference:System.dll `
  /reference:System.Windows.Forms.dll `
  "$launcherSrc"
if ($LASTEXITCODE -ne 0) { throw "编译 x86 桌面启动器失败" }

# 6. Optionally embed officecli.exe into payload
if ($IncludeOfficeCli) {
  $ocSrc = Join-Path $root "vendor\officecli\officecli.exe"
  if (-not (Test-Path $ocSrc)) {
    $ocSrc = Join-Path $env:LOCALAPPDATA "OfficeCLI\officecli.exe"
  }
  if (Test-Path $ocSrc) {
    $ocDst = Join-Path $stageDir "vendor\officecli"
    New-Item -ItemType Directory -Force $ocDst | Out-Null
    Copy-Item $ocSrc (Join-Path $ocDst "officecli.exe") -Force
    Write-Host "[OK] Payload includes embedded officecli.exe" -ForegroundColor Green
  }
}

# 7. Compress payload into _payload.zip
if (Test-Path $payloadZip) { Remove-Item $payloadZip -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageDir, $payloadZip, [System.IO.Compression.CompressionLevel]::Optimal, $false)

# 8. Compile single-file Win x86 Apple-Design Installer EXE
$uiHtmlPath = Join-Path $instDir "ui.html"
$instSrc = Join-Path $instDir "InstallerProgram.cs"
& $cscX86 `
  /nologo `
  /target:winexe `
  /platform:x86 `
  /optimize+ `
  "/win32icon:$iconPath" `
  "/out:$OutExe" `
  /reference:System.dll `
  /reference:System.Drawing.dll `
  /reference:System.Windows.Forms.dll `
  /reference:System.Web.Extensions.dll `
  /reference:System.IO.Compression.dll `
  /reference:System.IO.Compression.FileSystem.dll `
  "/reference:$coreDll" `
  "/reference:$wfDll" `
  "/resource:$payloadZip,PptReview.payload.zip" `
  "/resource:$uiHtmlPath,PptReview.ui.html" `
  "/resource:$coreDll,PptReview.Microsoft.Web.WebView2.Core.dll" `
  "/resource:$wfDll,PptReview.Microsoft.Web.WebView2.WinForms.dll" `
  "/resource:$loaderX86,PptReview.WebView2Loader.dll" `
  "$instSrc"
if ($LASTEXITCODE -ne 0) { throw "编译 x86 安装包失败" }

# Cleanup staging temp files
Remove-Item $stageDir -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item $payloadZip -Force -ErrorAction SilentlyContinue

# Verify PE32 x86 header
$bytes = [System.IO.File]::ReadAllBytes($OutExe)
$peOff = [BitConverter]::ToInt32($bytes, 0x3C)
$machine = [BitConverter]::ToUInt16($bytes, $peOff + 4)
$arch = if ($machine -eq 0x014c) { "PE32 (Win x86)" } else { "0x$($machine.ToString('X'))" }

Write-Host ""
Write-Host "Built Apple-Design Win x86 Installer:" -ForegroundColor Cyan
Write-Host "  File : $OutExe"
Write-Host "  Arch : $arch"
Write-Host "  Size : $([Math]::Round($bytes.Length / 1MB, 2)) MB ($($bytes.Length) bytes)"
