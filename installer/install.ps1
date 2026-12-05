# OfficePictureViewer install script (per-user HKCU, no admin required)
# Usage (Chinese Win10/11 default execution policy blocks unsigned scripts):
#   powershell -ExecutionPolicy Bypass -File .\install.ps1 [-DllPath <absolute path to dll>]
param(
    [string]$DllPath = ""
)

$ErrorActionPreference = "Stop"

$progId   = "OfficePictureViewer.Connect"
$clsid    = "8F3B2C11-4E7D-4A63-9B2A-5D1C0E9F7A21"
$friendly = "OfficePictureViewer"
$desc     = "Double-click pictures in Word to view them at original resolution (v3.1)"
$load     = 3

# 0) Warn if Word is running (deployed DLLs would be locked for overwrite)
$officeProcs = @()
foreach ($pn in @("WINWORD")) {
    if (Get-Process -Name $pn -ErrorAction SilentlyContinue) { $officeProcs += $pn }
}
if ($officeProcs.Count -gt 0) {
    Write-Host "WARNING: $($officeProcs -join ', ') is running. DLL overwrite may fail." -ForegroundColor Yellow
    Write-Host "         Please close Word first; continuing anyway (locked files are reported individually)." -ForegroundColor Yellow
}

# 1) Resolve deploy directory and DLL
if (-not $DllPath) {
    $candidate = Join-Path $PSScriptRoot "OfficePictureViewer.dll"
    if (Test-Path $candidate) { $DllPath = $candidate }
    else { throw "OfficePictureViewer.dll not found. Use -DllPath to specify." }
}
$DllPath = (Resolve-Path $DllPath).Path

# Deploy to user profile dir.
# v2.0.2+ is a NoPIA build: Office interop types are embedded in the main assembly,
# so only the main assembly + DocumentFormat.OpenXml deps are shipped.
$deployDir = Join-Path $env:LOCALAPPDATA "OfficePictureViewer"
New-Item -ItemType Directory -Force -Path $deployDir | Out-Null

# Self-healing per-file deploy (v2.2.3): a previous broken install can leave files
# read-only or with damaged ACLs; Copy-Item -Force alone fails on both.
# NOTE: takeown without /R must NOT take /D (only legal with /R); it prompts nothing
# for a single file. icacls uses the current user's SID ("*SID" form) - immune to
# spaces/localization in user names; "$env:USERNAME:F" would interpolate to "".
$sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value

function Copy-DeployFile {
    param([string]$Source, [string]$Dest)
    if (Test-Path $Dest) {
        # clear read-only flag
        try {
            $item = Get-Item $Dest -Force
            if ($item.IsReadOnly) { $item.IsReadOnly = $false }
        } catch {
            Write-Host "  (could not clear read-only on $(Split-Path $Dest -Leaf): $_)" -ForegroundColor Yellow
        }
        try {
            Copy-Item $Source $Dest -Force
            return $true
        } catch {
            # ACL damaged: re-take ownership, grant current user full control, retry once
            try {
                takeown /F "$Dest" 2>&1 | Out-Null
                icacls "$Dest" /grant "*${sid}:F" 2>&1 | Out-Null
                Copy-Item $Source $Dest -Force
                return $true
            } catch {
                Write-Host "  FAILED to deploy $(Split-Path $Dest -Leaf): $_" -ForegroundColor Red
                Write-Host "  (file may be locked by a running Word process - close Word and re-run)" -ForegroundColor Red
                return $false
            }
        }
    } else {
        try {
            Copy-Item $Source $Dest -Force
            return $true
        } catch {
            Write-Host "  FAILED to deploy $(Split-Path $Dest -Leaf): $_" -ForegroundColor Red
            return $false
        }
    }
}

$deployed = 0; $failed = 0
Get-ChildItem (Join-Path $PSScriptRoot "*.dll") | ForEach-Object {
    $dest = Join-Path $deployDir $_.Name
    if (Copy-DeployFile -Source $_.FullName -Dest $dest) { $deployed++ } else { $failed++ }
}
$deployedDll = Join-Path $deployDir "OfficePictureViewer.dll"
if (-not (Test-Path $deployedDll) -or $failed -gt 0) {
    throw "Deployment incomplete ($deployed ok, $failed failed). Fix the issues above and re-run."
}

# 2) HKCU COM registration (HKCU\Software\Classes takes precedence over HKLM, no admin needed)
$clsidKey = "HKCU:\Software\Classes\CLSID\{$clsid}"
New-Item -Path $clsidKey -Force | Out-Null
Set-ItemProperty -Path $clsidKey -Name "(default)" -Value "OfficePictureViewer.Connect"

$inproc = Join-Path $clsidKey "InprocServer32"
New-Item -Path $inproc -Force | Out-Null
Set-ItemProperty -Path $inproc -Name "(default)"       -Value "C:\Windows\System32\mscoree.dll"
Set-ItemProperty -Path $inproc -Name "Class"           -Value "OfficePictureViewer.Connect"
Set-ItemProperty -Path $inproc -Name "Assembly"        -Value "OfficePictureViewer, Version=2.0.0.0, Culture=neutral"
Set-ItemProperty -Path $inproc -Name "RuntimeVersion"  -Value "v4.0.30319"
Set-ItemProperty -Path $inproc -Name "CodeBase"        -Value ([uri] $deployedDll).AbsoluteUri
Set-ItemProperty -Path $inproc -Name "ThreadingModel"  -Value "Both"

$progIdKey = "HKCU:\Software\Classes\$progId"
New-Item -Path $progIdKey -Force | Out-Null
Set-ItemProperty -Path $progIdKey -Name "(default)" -Value $friendly
New-Item -Path (Join-Path $progIdKey "CLSID") -Force | Out-Null
Set-ItemProperty -Path (Join-Path $progIdKey "CLSID") -Name "(default)" -Value "{$clsid}"

# 3) Register for the supported Office host (Word)
foreach ($app in @("Word")) {
    $addinKey = "HKCU:\Software\Microsoft\Office\$app\Addins\$progId"
    New-Item -Path $addinKey -Force | Out-Null
    Set-ItemProperty -Path $addinKey -Name "FriendlyName"  -Value $friendly
    Set-ItemProperty -Path $addinKey -Name "Description"   -Value $desc
    Set-ItemProperty -Path $addinKey -Name "LoadBehavior"  -Value $load -Type DWord
}

# 3b) Remove legacy PowerPoint registration left by v2.0.x (PPT support dropped)
Remove-Item "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$progId" -Recurse -Force -ErrorAction SilentlyContinue
# Remove Excel registration left by v2.6.x (Excel support dropped in v3.0; clean upgrade leftovers)
Remove-Item "HKCU:\Software\Microsoft\Office\Excel\Addins\$progId" -Recurse -Force -ErrorAction SilentlyContinue

# 4) Clear Office Resiliency leftovers so Word stops prompting to disable the add-in
foreach ($app in @("Word")) {
    $resKey = "HKCU:\Software\Microsoft\Office\16.0\$app\Resiliency"
    if (Test-Path "$resKey\DisabledItems") { Remove-ItemProperty "$resKey\DisabledItems" * -ErrorAction SilentlyContinue }
    if (Test-Path "$resKey\CrashingAddinList") { Remove-ItemProperty "$resKey\CrashingAddinList" * -ErrorAction SilentlyContinue }
}

Write-Host "Install complete. Restart Word to take effect." -ForegroundColor Green
Write-Host "Deploy dir: $deployDir"
Write-Host ("Deployed DLLs: " + ((Get-ChildItem $deployDir -Filter *.dll | Measure-Object).Count) + " (copied ok: $deployed, failed: $failed)")
