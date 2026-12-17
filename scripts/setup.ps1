param(
  [switch]$EmbedOfficeCli,
  [switch]$SkipHostBuild,
  [switch]$SkipOrcaSync,
  [switch]$InstallOfficeAddin
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$binDir = Join-Path $env:USERPROFILE ".local\bin"
New-Item -ItemType Directory -Force $binDir | Out-Null

Write-Host "==> ppt-review 一键初始化（严格 0 端口模式）" -ForegroundColor Cyan
Write-Host "    项目根目录: $root"

# 1. Optional: embed local officecli.exe into vendor/officecli/
if ($EmbedOfficeCli) {
  $ocSrc = Join-Path $env:LOCALAPPDATA "OfficeCLI\officecli.exe"
  if (-not (Test-Path $ocSrc)) {
    $cmd = Get-Command officecli -ErrorAction SilentlyContinue
    if ($cmd) { $ocSrc = $cmd.Source }
  }
  if ($ocSrc -and (Test-Path $ocSrc)) {
    $ocDstDir = Join-Path $root "vendor\officecli"
    New-Item -ItemType Directory -Force $ocDstDir | Out-Null
    Copy-Item $ocSrc (Join-Path $ocDstDir "officecli.exe") -Force
    Write-Host "[OK] 已内嵌 officecli.exe -> $ocDstDir" -ForegroundColor Green
  } else {
    Write-Warning "未在本机找到 officecli.exe，将回退使用系统 PATH 或 PowerPoint COM 引擎。"
  }
}

# 2. Build zero-port WebView2 desktop host
if (-not $SkipHostBuild) {
  & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root "host-win\build.ps1")
  if ($LASTEXITCODE -ne 0) { throw "WebView2 桌面宿主编译失败" }
}

# 3. Install global CLI & MCP shims in ~/.local/bin
$cliCmd = "@echo off`r`nnode `"$root\cli\index.ts`" %*`r`n"
$mcpCmd = "@echo off`r`nnode `"$root\mcp\server.ts`" %*`r`n"
[System.IO.File]::WriteAllText((Join-Path $binDir "ppt-review.cmd"), $cliCmd, (New-Object System.Text.UTF8Encoding($false)))
[System.IO.File]::WriteAllText((Join-Path $binDir "ppt-review-mcp.cmd"), $mcpCmd, (New-Object System.Text.UTF8Encoding($false)))
Write-Host "[OK] 已安装命令到 $binDir (ppt-review / ppt-review-mcp)" -ForegroundColor Green

# 4. Sync Orca sidebar plugin
if (-not $SkipOrcaSync) {
  & node (Join-Path $root "scripts\sync-orca-plugin.mjs")
  Write-Host "[OK] 已同步 Orca 侧边栏插件到 $env:USERPROFILE\.orca\plugins\ppt-review" -ForegroundColor Green
}

# 5. Optional: Build & install Microsoft PowerPoint Ribbon Add-in + Lightweight Tray Daemon
if ($InstallOfficeAddin) {
  & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root "office-addin\install.ps1")
  if ($LASTEXITCODE -ne 0) { throw "Office PowerPoint 插件安装失败" }
}

Write-Host ""
Write-Host "完成！请确保 $binDir 已加入 PATH，然后运行:" -ForegroundColor Cyan
Write-Host "  ppt-review doctor"
Write-Host "  ppt-review open <你的文件.pptx>"
