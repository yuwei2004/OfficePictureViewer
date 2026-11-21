# OfficePictureViewer 安装脚本（HKCU，无需管理员）
# 用法：pwsh/PowerShell 中运行  .\install.ps1 [-DllPath <dll 绝对路径>]
param(
    [string]$DllPath = ""
)

$ErrorActionPreference = "Stop"

$progId   = "OfficePictureViewer.Connect"
$clsid    = "8F3B2C11-4E7D-4A63-9B2A-5D1C0E9F7A21"
$friendly = "OfficePictureViewer"
$desc     = "双击查看文档内嵌图片的原始分辨率（v2.0，Word/Excel/PowerPoint）"
$load     = 3

# 1) 确定部署目录与 DLL
if (-not $DllPath) {
    $candidate = Join-Path $PSScriptRoot "OfficePictureViewer.dll"
    if (Test-Path $candidate) { $DllPath = $candidate }
    else { throw "未找到 OfficePictureViewer.dll，请用 -DllPath 指定" }
}
$DllPath = (Resolve-Path $DllPath).Path

# 部署到用户目录（Release 包解压目录可能被移动，程序本体放固定位置）
$deployDir = Join-Path $env:LOCALAPPDATA "OfficePictureViewer"
New-Item -ItemType Directory -Force -Path $deployDir | Out-Null
Copy-Item $DllPath $deployDir -Force
$deployedDll = Join-Path $deployDir "OfficePictureViewer.dll"

# 2) HKCU COM 注册（HKCU\Software\Classes 优先于 HKLM，无需管理员）
$clsidKey = "HKCU:\Software\Classes\CLSID\{$clsid}"
New-Item -Path $clsidKey -Force | Out-Null
Set-ItemProperty -Path $clsidKey -Name "(default)" -Value "OfficePictureViewer.Connect"

$inproc = Join-Path $clsidKey "InprocServer32"
New-Item -Path $inproc -Force | Out-Null
Set-ItemProperty -Path $inproc -Name "(default)" -Value "C:\Windows\System32\mscoree.dll"
Set-ItemProperty -Path $inproc -Name "Class"          -Value "OfficePictureViewer.Connect"
Set-ItemProperty -Path $inproc -Name "Assembly"       -Value "OfficePictureViewer, Version=2.0.0.0, Culture=neutral"
Set-ItemProperty -Path $inproc -Name "RuntimeVersion" -Value "v4.0.30319"
Set-ItemProperty -Path $inproc -Name "CodeBase"       -Value ([uri] $deployedDll).AbsoluteUri
Set-ItemProperty -Path $inproc -Name "ThreadingModel" -Value "Both"

$progIdKey = "HKCU:\Software\Classes\$progId"
New-Item -Path $progIdKey -Force | Out-Null
Set-ItemProperty -Path $progIdKey -Name "(default)" -Value $friendly
New-Item -Path (Join-Path $progIdKey "CLSID") -Force | Out-Null
Set-ItemProperty -Path (Join-Path $progIdKey "CLSID") -Name "(default)" -Value "{$clsid}"

# 3) 三个宿主的 Addins 注册
foreach ($app in @("Word", "Excel", "PowerPoint")) {
    $addinKey = "HKCU:\Software\Microsoft\Office\$app\Addins\$progId"
    New-Item -Path $addinKey -Force | Out-Null
    Set-ItemProperty -Path $addinKey -Name "FriendlyName"  -Value $friendly
    Set-ItemProperty -Path $addinKey -Name "Description"   -Value $desc
    Set-ItemProperty -Path $addinKey -Name "LoadBehavior"  -Value $load -Type DWord
}

Write-Host "安装完成。请重启 Word / Excel / PowerPoint 后生效。" -ForegroundColor Green
Write-Host "部署位置: $deployedDll"
