# PrismSheet 一键打包：onedir 目录版、无控制台、嵌入 assets\icon.ico。
# 用法（在系统执行策略允许运行本地脚本时）：
#   powershell -File .\build.ps1
#   powershell -File .\build.ps1 -Clean -SmokeTest
#   powershell -File .\build.ps1 -Console       # 调试版，保留控制台
#   powershell -File .\build.ps1 -SkipInstall   # 不访问 pip
# 若执行策略禁止脚本，不要绕过策略；可直接运行：
#   .venv\Scripts\python.exe -m PyInstaller --noconfirm --clean PrismSheet.spec
[CmdletBinding()]
param(
    [switch]$Clean,
    [switch]$Console,
    [switch]$SkipInstall,
    [switch]$SmokeTest
)

$ErrorActionPreference = "Stop"
Set-StrictMode -Version Latest

$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $Root
$VenvDir = Join-Path $Root ".venv"
$Python = Join-Path $VenvDir "Scripts\python.exe"
$BuildDir = Join-Path $Root "build"
$DistDir = Join-Path $Root "dist"
$AppDir = Join-Path $DistDir "PrismSheet"
$Exe = Join-Path $AppDir "PrismSheet.exe"
$Spec = Join-Path $Root "PrismSheet.spec"
$IconScript = Join-Path $Root "scripts\make_icon.py"
$Icon = Join-Path $Root "assets\icon.ico"

function Step([string]$Message) {
    Write-Host ""
    Write-Host $Message -ForegroundColor Cyan
}

Step "[1/5] 检查虚拟环境"
if (-not (Test-Path $Python -PathType Leaf)) {
    Write-Host "      未找到 .venv，使用 PATH 中的 python 创建（推荐 Python 3.11）"
    & python -m venv $VenvDir
    if ($LastExitCode -ne 0) { throw "无法创建 .venv，请检查 Python 安装。" }
}
$PyVersion = & $Python -c "import sys; print(sys.version.split()[0])"
Write-Host "      Python $PyVersion"

if ($SkipInstall) {
    Step "[2/5] 跳过依赖安装 (-SkipInstall)"
} else {
    Step "[2/5] 安装运行与打包依赖"
    & $Python -m pip install --disable-pip-version-check --quiet `
        -r (Join-Path $Root "requirements.txt") `
        -r (Join-Path $Root "requirements-dev.txt")
    if ($LastExitCode -ne 0) { throw "依赖安装失败，请检查网络或 pip 源。" }
}

Step "[3/5] 生成多尺寸应用图标"
& $Python $IconScript $Icon
if ($LastExitCode -ne 0 -or -not (Test-Path $Icon -PathType Leaf)) {
    throw "图标生成失败：$Icon"
}
if (-not (Test-Path $Spec -PathType Leaf)) { throw "缺少打包配置：$Spec" }

if ($Clean) {
    Step "[4/5] 清理构建目录"
    if (Get-Process -Name "PrismSheet" -ErrorAction SilentlyContinue) {
        throw "PrismSheet.exe 正在运行，请先关闭再使用 -Clean。"
    }
    foreach ($Dir in @($BuildDir, $DistDir)) {
        if (Test-Path $Dir) { Remove-Item -Recurse -Force $Dir }
    }
} else {
    Step "[4/5] 保留构建目录（PyInstaller --clean 会清理分析缓存）"
}

Step "[5/5] 调用 PyInstaller"
$PreviousConsole = $env:PRISMSHEET_CONSOLE
try {
    if ($Console) { $env:PRISMSHEET_CONSOLE = "1" }
    else { $env:PRISMSHEET_CONSOLE = "0" }
    & $Python -m PyInstaller --noconfirm --clean `
        --distpath $DistDir --workpath (Join-Path $BuildDir "pyinstaller") $Spec
    if ($LastExitCode -ne 0) { throw "PyInstaller 构建失败（退出码 $LastExitCode）。" }
} finally {
    $env:PRISMSHEET_CONSOLE = $PreviousConsole
}
if (-not (Test-Path $Exe -PathType Leaf)) { throw "构建结束但未找到 $Exe" }

$Item = Get-Item $Exe
$SizeMb = [math]::Round($Item.Length / 1MB, 2)
Write-Host ""
Write-Host "构建成功：$($Item.FullName)" -ForegroundColor Green
Write-Host "精确大小：$($Item.Length) 字节 ($SizeMb MiB)" -ForegroundColor Green

if ($SmokeTest) {
    Step "冒烟测试：以 offscreen 模式启动 6 秒"
    $PreviousPlatform = $env:QT_QPA_PLATFORM
    try {
        $env:QT_QPA_PLATFORM = "offscreen"
        $Process = Start-Process -FilePath $Exe -PassThru
        Start-Sleep -Seconds 6
        if ($Process.HasExited) {
            throw "程序提前退出（退出码 $($Process.ExitCode)）；请用 -Console 重建排查。"
        }
        Write-Host "启动检查通过，进程持续运行。" -ForegroundColor Green
        Stop-Process -Id $Process.Id -Force
    } finally {
        $env:QT_QPA_PLATFORM = $PreviousPlatform
    }
}
