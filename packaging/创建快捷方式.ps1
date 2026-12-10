# =====================================================================
#  Misaka 财务分析 · 创建桌面 / 开始菜单快捷方式
#  运行：右键 -> 使用 PowerShell 运行
# =====================================================================

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$ScriptDir   = Split-Path -Parent $MyInvocation.MyCommand.Path
$ProjectRoot = Split-Path -Parent $ScriptDir
$Target      = Join-Path $ProjectRoot 'gui\app.py'
$IconPath    = Join-Path $ProjectRoot 'gui\assets\app.ico'

# 探测 pythonw.exe（优先 .venv）
$PythonW = $null
$venvPyw = Join-Path $ProjectRoot '.venv\Scripts\pythonw.exe'
$venvPy  = Join-Path $ProjectRoot '.venv\Scripts\python.exe'
if (Test-Path $venvPyw) {
    $PythonW = $venvPyw
} elseif (Test-Path $venvPy) {
    $PythonW = $venvPy
} else {
    try { $pywCmd = Get-Command pythonw -ErrorAction SilentlyContinue } catch {}
    if ($pywCmd) { $PythonW = $pywCmd.Source }
    if (-not $PythonW) {
        try { $pyCmd = Get-Command python -ErrorAction SilentlyContinue } catch {}
        if ($pyCmd) { $PythonW = $pyCmd.Source }
    }
}

if (-not $PythonW) {
    Write-Host "[ERROR] 找不到 Python，请先运行 安装环境.bat" -ForegroundColor Red
    Read-Host '按回车退出'
    exit 1
}

Write-Host "项目根 : $ProjectRoot"
Write-Host "解释器 : $PythonW"

$WshShell = New-Object -ComObject WScript.Shell

$Desktop   = [Environment]::GetFolderPath('Desktop')
$StartMenu = [Environment]::GetFolderPath('StartMenu')

$Shortcuts = @(
    @{ Path = (Join-Path $Desktop   'Misaka 财务分析.lnk'); Desc = '桌面' },
    @{ Path = (Join-Path $StartMenu 'Misaka 财务分析.lnk'); Desc = '开始菜单' }
)

foreach ($s in $Shortcuts) {
    $sc = $WshShell.CreateShortcut($s.Path)
    $sc.TargetPath       = $PythonW
    $sc.Arguments       = "`"$Target`""
    $sc.WorkingDirectory = $ProjectRoot
    $sc.Description      = 'Misaka 财务分析工具'
    if (Test-Path $IconPath) { $sc.IconLocation = $IconPath }
    $sc.Save()
    Write-Host "[OK] $($s.Desc) 快捷方式: $($s.Path)" -ForegroundColor Green
}

Write-Host ''
Write-Host '完成！可以在桌面或开始菜单找到「Misaka 财务分析」快捷方式。' -ForegroundColor Cyan
Write-Host ''
Read-Host '按回车退出'
