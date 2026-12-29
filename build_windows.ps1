# Build a single-file Windows .exe with PyInstaller.
# 用法（在仓库根目录，PowerShell）:  .\build_windows.ps1
# 产物: dist\excel-reconcile.exe  +  dist\excel-reconcile.exe.sha256
# 使用者无需安装 Python：双击打开图形界面，或把两个文件拖到 exe 图标上直接对账。
$ErrorActionPreference = "Stop"

python --version
python -m pip install --upgrade pip
python -m pip install . pyinstaller

python -m PyInstaller `
  --onefile `
  --name excel-reconcile `
  --paths src `
  --collect-submodules excel_reconcile `
  launcher.py

$exe = "dist\excel-reconcile.exe"
if (-not (Test-Path $exe)) { throw "构建失败：没找到 $exe" }

# 附 SHA-256 校验值，发布时一起给出，使用者可核对下载文件未被篡改
$hash = (Get-FileHash $exe -Algorithm SHA256).Hash.ToLower()
"$hash  excel-reconcile.exe" | Out-File -Encoding ascii "$exe.sha256"
Write-Host "完成: $exe"
Write-Host "SHA-256: $hash"
Write-Host "验证: 断网双击运行应打开图形界面；把银行流水和账本两个文件拖到 exe 图标上应直接生成对账报告.xlsx"
