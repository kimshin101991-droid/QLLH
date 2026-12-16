param(
    [string]$Version = "",
    [string]$Notes = "",
    [switch]$NoPrompt
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$ProjDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $ProjDir

$PyExe = if (Test-Path ".\.venv\Scripts\python.exe") { ".\.venv\Scripts\python.exe" } else { "python" }
$PyiExe = if (Test-Path ".\.venv\Scripts\pyinstaller.exe") { ".\.venv\Scripts\pyinstaller.exe" } else { "pyinstaller" }

$CurrentVer = (& $PyExe -c "from core.updater import APP_VERSION; print(APP_VERSION)").Trim()

if (-not $NoPrompt -and [string]::IsNullOrWhiteSpace($Version)) {
    Write-Host "============================================================" -ForegroundColor Cyan
    Write-Host "  DONG GOI BAN PHAT HANH CAP NHAT TRUC TIEP (QUAN LY LOP HOC)" -ForegroundColor Cyan
    Write-Host "============================================================" -ForegroundColor Cyan
    Write-Host "Phien ban hien tai trong code: v$CurrentVer"
    $inVer = Read-Host "Nhap so phien ban moi (VD: 2.0.1) hoac bam Enter de giu v$CurrentVer"
    if (-not [string]::IsNullOrWhiteSpace($inVer)) {
        $Version = $inVer.Trim().TrimStart("v", "V")
    } else {
        $Version = $CurrentVer
    }
    if ([string]::IsNullOrWhiteSpace($Notes)) {
        $inNotes = Read-Host "Nhap ghi chu cap nhat ngan (hoac Enter de dung changelog mac dinh)"
        $Notes = $inNotes.Trim()
    }
} elseif ([string]::IsNullOrWhiteSpace($Version)) {
    $Version = $CurrentVer
} else {
    $Version = $Version.Trim().TrimStart("v", "V")
}

# Update APP_VERSION & APP_RELEASE_DATE in core\updater.py if bumped
if ($Version -ne $CurrentVer) {
    $Today = (Get-Date).ToString("dd/MM/yyyy")
    $env:QLH_UPD_VER = $Version
    $env:QLH_UPD_DATE = $Today
    $env:QLH_UPD_NOTES = $Notes
    $UpdateScript = @'
import os, re
ver = os.environ["QLH_UPD_VER"]
rel_date = os.environ["QLH_UPD_DATE"]
notes = os.environ.get("QLH_UPD_NOTES", "")
path = os.path.join("core", "updater.py")
with open(path, "r", encoding="utf-8") as f:
    txt = f.read()
txt = re.sub(r'APP_VERSION\s*=\s*"[^"]*"', f'APP_VERSION = "{ver}"', txt, count=1)
txt = re.sub(r'APP_RELEASE_DATE\s*=\s*"[^"]*"', f'APP_RELEASE_DATE = "{rel_date}"', txt, count=1)
if notes:
    safe_notes = notes.replace("\\", "\\\\").replace('"', '\\"')
    txt = re.sub(r'APP_CHANGELOG\s*=\s*\([\s\S]*?\)', f'APP_CHANGELOG = (\n    "• {safe_notes}"\n)', txt, count=1)
with open(path, "w", encoding="utf-8") as f:
    f.write(txt)
print(f"Updated core/updater.py -> v{ver} ({rel_date})")
'@
    $UpdateScript | & $PyExe -
    if ($LASTEXITCODE -ne 0) { throw "Khong cap nhat duoc core\updater.py" }
}

Write-Host "`n[1/4] Dang dong goi AutoGhepGiaoAnTuan.exe..." -ForegroundColor Yellow
& $PyiExe --noconfirm AutoGhepGiaoAnTuan.spec
if ($LASTEXITCODE -ne 0) { throw "Build AutoGhepGiaoAnTuan.spec that bai" }

Write-Host "[2/4] Dang dong goi QuanLyLopHoc (--onedir)..." -ForegroundColor Yellow
& $PyiExe --noconfirm QuanLyLopHoc.spec
if ($LASTEXITCODE -ne 0) { throw "Build QuanLyLopHoc.spec that bai" }

Write-Host "[3/4] Dang dong goi CaiDat_QuanLyLopHoc.exe..." -ForegroundColor Yellow
& $PyiExe --noconfirm CaiDat_QuanLyLopHoc.spec
if ($LASTEXITCODE -ne 0) { throw "Build CaiDat_QuanLyLopHoc.spec that bai" }

Copy-Item -Force "dist\AutoGhepGiaoAnTuan.exe" "AutoGhepGiaoAnTuan.exe"
Copy-Item -Force "dist\CaiDat_QuanLyLopHoc.exe" "CaiDat_QuanLyLopHoc.exe"

Write-Host "[4/4] Dang tao thu muc phat hanh release_v$Version..." -ForegroundColor Yellow
$RelDir = Join-Path $ProjDir "release_v$Version"
if (Test-Path $RelDir) { Remove-Item -Recurse -Force $RelDir }
New-Item -ItemType Directory -Path $RelDir | Out-Null

$ZipPath = Join-Path $RelDir "QuanLyLopHoc_Update.zip"
$PortOut = Join-Path $RelDir "AutoGhepGiaoAnTuan.exe"
$InstOut = Join-Path $RelDir "CaiDat_QuanLyLopHoc.exe"
Copy-Item -Force "dist\AutoGhepGiaoAnTuan.exe" $PortOut
Copy-Item -Force "dist\CaiDat_QuanLyLopHoc.exe" $InstOut

$env:QLH_REL_DIR = $RelDir
$env:QLH_REL_NOTES = $Notes
$PackScript = @'
import hashlib, json, os, zipfile
from core.updater import APP_VERSION, APP_RELEASE_DATE, APP_CHANGELOG

rel_dir = os.environ["QLH_REL_DIR"]
notes_override = os.environ.get("QLH_REL_NOTES", "")
src_dir = os.path.join("dist", "QuanLyLopHoc")
zip_path = os.path.join(rel_dir, "QuanLyLopHoc_Update.zip")

with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
    for root, _, files in os.walk(src_dir):
        for fn in files:
            full = os.path.join(root, fn)
            rel = os.path.relpath(full, src_dir)
            zf.write(full, rel)

def sha256_of(p):
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()

tag = f"v{APP_VERSION}"
base_dl = f"https://github.com/kimshin101991-droid/QLLH/releases/download/{tag}"
manifest = {
    "version": APP_VERSION,
    "release_date": APP_RELEASE_DATE,
    "notes": notes_override or APP_CHANGELOG,
    "zip_url": f"{base_dl}/QuanLyLopHoc_Update.zip",
    "portable_url": f"{base_dl}/AutoGhepGiaoAnTuan.exe",
    "installer_url": f"{base_dl}/CaiDat_QuanLyLopHoc.exe",
    "sha256_zip": sha256_of(zip_path),
    "sha256_portable": sha256_of(os.path.join(rel_dir, "AutoGhepGiaoAnTuan.exe")),
    "sha256_installer": sha256_of(os.path.join(rel_dir, "CaiDat_QuanLyLopHoc.exe")),
}
with open(os.path.join(rel_dir, "version.json"), "w", encoding="utf-8") as f:
    json.dump(manifest, f, ensure_ascii=False, indent=2)

print(f"RELEASE_OK:{APP_VERSION}")
'@
$PackScript | & $PyExe -
if ($LASTEXITCODE -ne 0) { throw "Tao goi phat hanh ZIP / version.json that bai" }

Write-Host "`n============================================================" -ForegroundColor Green
Write-Host "  DA BUILD XONG BAN PHAT HANH v$Version TAI:" -ForegroundColor Green
Write-Host "  $RelDir" -ForegroundColor White
Write-Host "  1. QuanLyLopHoc_Update.zip   -> Ben kia update truc tiep (khong can cai lai)"
Write-Host "  2. AutoGhepGiaoAnTuan.exe    -> Ban chay truc tiep (tu update truc tiep)"
Write-Host "  3. CaiDat_QuanLyLopHoc.exe   -> Bo cai cho may moi (co ca update ngam)"
Write-Host "  4. version.json              -> Dung khi host len Hosting / Pages / R2"
Write-Host "============================================================" -ForegroundColor Green

if (-not $NoPrompt) {
    Start-Process explorer.exe $RelDir
}
