# OfficePictureViewer uninstall script (no admin required)
# Usage: powershell -ExecutionPolicy Bypass -File .\uninstall.ps1
$ErrorActionPreference = "SilentlyContinue"

$progId = "OfficePictureViewer.Connect"
$clsid  = "8F3B2C11-4E7D-4A63-9B2A-5D1C0E9F7A21"

$officeProcs = @()
foreach ($pn in @("WINWORD", "EXCEL")) {
    if (Get-Process -Name $pn -ErrorAction SilentlyContinue) { $officeProcs += $pn }
}
if ($officeProcs.Count -gt 0) {
    Write-Host "WARNING: $($officeProcs -join ', ') is running; deployed DLLs may stay locked." -ForegroundColor Yellow
}

foreach ($app in @("Word", "Excel")) {
    Remove-Item "HKCU:\Software\Microsoft\Office\$app\Addins\$progId" -Recurse -Force
}
# Also remove legacy PowerPoint registration left by v2.0.x
Remove-Item "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$progId" -Recurse -Force
Remove-Item "HKCU:\Software\Classes\$progId" -Recurse -Force
Remove-Item "HKCU:\Software\Classes\CLSID\{$clsid}" -Recurse -Force

# Deploy dir removal with self-heal (read-only/ACL-damaged leftovers from broken installs)
# takeown without /R takes no /D; icacls uses "*SID" form (see install.ps1 notes)
$sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
$deployDir = Join-Path $env:LOCALAPPDATA "OfficePictureViewer"
if (Test-Path $deployDir) {
    Get-ChildItem $deployDir -File | ForEach-Object {
        try { $_.IsReadOnly = $false } catch { }
        takeown /F $_.FullName 2>&1 | Out-Null
        icacls $_.FullName /grant "*${sid}:F" 2>&1 | Out-Null
    }
    Remove-Item $deployDir -Recurse -Force
    if (Test-Path $deployDir) {
        Write-Host "Note: $deployDir could not be fully removed (files locked or ACL-denied); it is unregistered and safe to delete later." -ForegroundColor Yellow
    }
}

Write-Host "Uninstall complete. Restart Word to take effect." -ForegroundColor Green
