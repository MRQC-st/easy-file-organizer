# FileForge EXE 打包脚本（Windows PowerShell 5.1+ 兼容）
# 用法: .\scripts\build_exe.ps1
# 产物: dist\FileForge.exe（onefile，含图标与资源），并自动运行冒烟验证。

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

Write-Host "== [1/4] 安装依赖 =="
pip install -r requirements.txt -q
if ($LASTEXITCODE -ne 0) {
    # requirements 钉的是 py3.8/3.12 轮子线；新 Python（如 3.13）本地装不上旧钉版时回退：
    # 验证当前环境已可 import 全部关键库，缺哪个报哪个
    Write-Host "WARN: strict requirements install failed, fallback to import check"
    python scripts\check_imports.py
    if ($LASTEXITCODE -ne 0) { throw "runtime deps missing in current env" }
}
pip install -r requirements-build.txt -q
if ($LASTEXITCODE -ne 0) { throw "pip install requirements-build.txt failed" }

Write-Host "== [2/4] 生成图标 =="
python scripts\make_icon.py
if ($LASTEXITCODE -ne 0) { throw "make_icon.py failed" }

Write-Host "== [3/4] PyInstaller onefile 打包 =="
# --collect-data customtkinter: ctk 运行时读包内主题 JSON，onefile 必须收集
# --add-data icons: app.py 从 _MEIPASS\icons 加载界面图标
# --exclude-module: markdown 经 importlib.metadata 注册扩展，会把全环境无关包
#   （gradio/torch/transformers 等）拖进分析图；按真实依赖闭包排除（见
#   scripts/make_pyinstaller_excludes.py，清单入库可 review）
$excludes = Get-Content scripts\pyinstaller_excludes.txt | Where-Object { $_ -and -not $_.StartsWith("#") }
$pyiArgs = @("--noconfirm", "--clean", "--onefile", "--windowed",
  "--name", "FileForge",
  "--icon", "assets\fileforge.ico",
  "--add-data", "icons;icons",
  "--collect-data", "customtkinter")
# Anaconda 布局：stdlib pyd（_tkinter/_ctypes/_sqlite3/_ssl/lzma/bz2）依赖的 DLL
# 在 <prefix>\Library\bin，PyInstaller 解析不到时手动补入；python.org 布局自动跳过
$libbin = Join-Path (python -c "import os,sys;print(sys.prefix)") "Library\bin"
foreach ($dll in @("tcl86t.dll", "tk86t.dll", "sqlite3.dll", "ffi.dll", "ffi-8.dll",
                   "libcrypto-3-x64.dll", "libssl-3-x64.dll", "liblzma.dll", "libbz2.dll")) {
    $p = Join-Path $libbin $dll
    if (Test-Path $p) { $pyiArgs += @("--add-binary", "$p;.") }
}
foreach ($m in $excludes) { $pyiArgs += @("--exclude-module", $m) }
pyinstaller @pyiArgs main.py
if ($LASTEXITCODE -ne 0) { throw "pyinstaller failed" }

Write-Host "== [4/4] 冒烟验证 =="
$smokeResult = Join-Path $env:TEMP ("ff_smoke_{0}.json" -f (Get-Date -Format "yyyyMMddHHmmss"))
$env:FF_SMOKE = $smokeResult
$proc = Start-Process -FilePath "dist\FileForge.exe" -PassThru
# onefile 首次解压+启动实测可超 60s，窗口留足
$deadline = (Get-Date).AddSeconds(240)
$ok = $false
while ((Get-Date) -lt $deadline) {
    if (Test-Path $smokeResult) { $ok = $true; break }
    Start-Sleep -Seconds 2
}
if (-not $ok) {
    Stop-Process -Id $proc.Id -Force -ErrorAction SilentlyContinue
    throw "smoke timeout: result file not written in 240s"
}
Get-Content $smokeResult -Raw
$smoke = Get-Content $smokeResult -Raw | ConvertFrom-Json
if (-not $smoke.ok) { throw "smoke failed: $smokeResult" }
Write-Host "== SMOKE PASSED =="
Write-Host "EXE ready: dist\FileForge.exe"
