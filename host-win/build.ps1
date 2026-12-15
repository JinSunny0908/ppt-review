$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$vendorDir = Join-Path $root "vendor\webview2"
$distDir = Join-Path $PSScriptRoot "dist"
$outExe = Join-Path $distDir "ppt-review-host.exe"
$srcFile = Join-Path $PSScriptRoot "Program.cs"

New-Item -ItemType Directory -Force $vendorDir, $distDir | Out-Null

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) {
  throw "找不到 .NET Framework 64 位编译器: $csc"
}

function Find-Dll($name) {
  $local = Join-Path $vendorDir $name
  if (Test-Path $local) { return $local }

  $searchRoots = @(
    "C:\Program Files\Microsoft OfficePLUS",
    "C:\Program Files\Microsoft Office\root\Office16",
    "C:\Program Files\WSL\wslsettings",
    "C:\Program Files\Intel\Intel Graphics Software",
    "$env:USERPROFILE\.nuget\packages\microsoft.web.webview2",
    "C:\Program Files",
    "C:\Program Files (x86)"
  ) | Where-Object { Test-Path $_ }

  foreach ($sr in $searchRoots) {
    $found = Get-ChildItem $sr -Recurse -Depth 5 -Filter $name -ErrorAction SilentlyContinue |
      Where-Object { $_.FullName -notlike '*\x86\*' -and $_.FullName -notlike '*\arm64\*' } |
      Select-Object -First 1
    if ($found) {
      Copy-Item $found.FullName $local -Force
      return $local
    }
  }
  return $null
}

$coreDll = Find-Dll "Microsoft.Web.WebView2.Core.dll"
$wfDll = Find-Dll "Microsoft.Web.WebView2.WinForms.dll"
$loaderDll = Find-Dll "WebView2Loader.dll"

foreach ($pair in @(
  @("Microsoft.Web.WebView2.Core.dll", $coreDll),
  @("Microsoft.Web.WebView2.WinForms.dll", $wfDll),
  @("WebView2Loader.dll", $loaderDll)
)) {
  if (-not $pair[1] -or -not (Test-Path $pair[1])) {
    throw "未找到 $($pair[0])。请安装 Microsoft.Web.WebView2 SDK 或将其放入 vendor\webview2\ 目录。"
  }
}

Copy-Item $coreDll $distDir -Force
Copy-Item $wfDll $distDir -Force
Copy-Item $loaderDll $distDir -Force

& $csc `
  /nologo `
  /target:winexe `
  /platform:x64 `
  /optimize+ `
  /out:$outExe `
  /reference:System.dll `
  /reference:System.Drawing.dll `
  /reference:System.Windows.Forms.dll `
  /reference:$coreDll `
  /reference:$wfDll `
  $srcFile

if ($LASTEXITCODE -ne 0) {
  throw "csc 编译失败，退出码: $LASTEXITCODE"
}

Write-Output "Built zero-port WebView2 host: $outExe"
Get-Item $outExe | Select-Object FullName, Length
