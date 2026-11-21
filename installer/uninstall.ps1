# OfficePictureViewer 卸载脚本（无需管理员）
$ErrorActionPreference = "SilentlyContinue"

$progId = "OfficePictureViewer.Connect"
$clsid  = "8F3B2C11-4E7D-4A63-9B2A-5D1C0E9F7A21"

foreach ($app in @("Word", "Excel", "PowerPoint")) {
    Remove-Item "HKCU:\Software\Microsoft\Office\$app\Addins\$progId" -Recurse -Force
}
Remove-Item "HKCU:\Software\Classes\$progId" -Recurse -Force
Remove-Item "HKCU:\Software\Classes\CLSID\{$clsid}" -Recurse -Force
Remove-Item (Join-Path $env:LOCALAPPDATA "OfficePictureViewer") -Recurse -Force

Write-Host "卸载完成。请重启 Office 应用。" -ForegroundColor Green
