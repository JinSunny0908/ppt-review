$ErrorActionPreference = 'Stop'

# Stop running tray companion
Get-Process -Name 'ppt-review-tray' -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 200

$clsid = '{D8F2A914-7B41-4E53-9C10-5E81B4A20301}'
$progId = 'PptReview.OfficeRibbon'

foreach ($view in @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32)) {
  $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
  try {
    foreach ($sub in @(
      "Software\Microsoft\Office\PowerPoint\Addins\$progId",
      "Software\Classes\$progId",
      "Software\Classes\CLSID\$clsid"
    )) {
      try { $hkcu.DeleteSubKeyTree($sub, $false) } catch {}
    }
  } finally {
    $hkcu.Close()
  }
}

$installDir = Join-Path $env:LOCALAPPDATA 'ppt-review\office-addin'
if (Test-Path $installDir) {
  Remove-Item -Path $installDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "[OK] Uninstalled PowerPoint Ribbon Add-in & Tray Companion cleanly." -ForegroundColor Green
