# =====================================================================
#  Misaka 财务分析 · 创建桌面 / 开始菜单快捷方式（无黑框 + 程序图标）
#  运行：右键 -> 使用 PowerShell 运行
# =====================================================================

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$ScriptDir   = Split-Path -Parent $MyInvocation.MyCommand.Path
$ProjectRoot = Split-Path -Parent $ScriptDir
$VbsPath     = Join-Path $ScriptDir '启动（无黑框）.vbs'
$IconPath    = Join-Path $ProjectRoot 'gui\assets\app.ico'

if (-not (Test-Path $VbsPath)) {
    Write-Host "[ERROR] 找不到 $VbsPath" -ForegroundColor Red
    Read-Host '按回车退出'
    exit 1
}

Write-Host "项目根 : $ProjectRoot"
Write-Host "目标   : $VbsPath"
if (Test-Path $IconPath) { Write-Host "图标   : $IconPath" } else { Write-Host "图标   : (未找到，将使用默认)" -ForegroundColor Yellow }

$WshShell = New-Object -ComObject WScript.Shell

$Desktop   = [Environment]::GetFolderPath('Desktop')
$StartMenu = [Environment]::GetFolderPath('StartMenu')

$Shortcuts = @(
    @{ Path = (Join-Path $Desktop   'Misaka 财务分析.lnk'); Desc = '桌面' },
    @{ Path = (Join-Path $StartMenu 'Misaka 财务分析.lnk'); Desc = '开始菜单' }
)

foreach ($s in $Shortcuts) {
    $sc = $WshShell.CreateShortcut($s.Path)
    $sc.TargetPath       = $VbsPath
    $sc.WorkingDirectory = $ScriptDir
    $sc.Description      = 'Misaka 财务分析工具'
    if (Test-Path $IconPath) { $sc.IconLocation = $IconPath }
    $sc.Save()
    Write-Host "[OK] $($s.Desc) 快捷方式: $($s.Path)" -ForegroundColor Green
}

Write-Host ''
Write-Host '完成！可以在桌面或开始菜单找到「Misaka 财务分析」快捷方式。' -ForegroundColor Cyan
Write-Host ''
Read-Host '按回车退出'
