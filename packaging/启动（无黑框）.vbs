' =====================================================================
'  Misaka 财务分析 · 静默启动（无黑色控制台窗口）
'  Python 探测优先级：
'    1. %USERPROFILE%\.conda\envs\finance_env\pythonw.exe  （用户已有）
'    2. .venv\Scripts\pythonw.exe                         （安装环境.bat 建）
' =====================================================================

Option Explicit

Dim fso, sh, scriptDir, projectRoot, target, logPath
Dim pythonExe, errCode, envPath

Set fso = CreateObject("Scripting.FileSystemObject")
Set sh  = CreateObject("WScript.Shell")

scriptDir   = fso.GetParentFolderName(WScript.ScriptFullName)
projectRoot = fso.GetParentFolderName(scriptDir)
target      = fso.BuildPath(projectRoot, "gui\app.py")
logPath     = fso.BuildPath(projectRoot, "runtime_error.log")

' --- Step 1: conda env ---
pythonExe = ""
envPath = fso.BuildPath(sh.ExpandEnvironmentStrings("%USERPROFILE%"), ".conda\envs\finance_env")
If fso.FileExists(fso.BuildPath(envPath, "pythonw.exe")) Then
    pythonExe = fso.BuildPath(envPath, "pythonw.exe")
ElseIf fso.FileExists(fso.BuildPath(envPath, "python.exe")) Then
    pythonExe = fso.BuildPath(envPath, "python.exe")
End If

' --- Step 2: 项目根 .venv ---
If pythonExe = "" Then
    envPath = fso.BuildPath(projectRoot, ".venv\Scripts")
    If fso.FileExists(fso.BuildPath(envPath, "pythonw.exe")) Then
        pythonExe = fso.BuildPath(envPath, "pythonw.exe")
    ElseIf fso.FileExists(fso.BuildPath(envPath, "python.exe")) Then
        pythonExe = fso.BuildPath(envPath, "python.exe")
    End If
End If

If pythonExe = "" Then
    MsgBox "找不到 Python 环境。" & vbCrLf & vbCrLf & _
           "已尝试：" & vbCrLf & _
           "  ① " & sh.ExpandEnvironmentStrings("%USERPROFILE%") & "\.conda\envs\finance_env" & vbCrLf & _
           "  ② " & projectRoot & "\.venv" & vbCrLf & vbCrLf & _
           "请先运行 packaging\安装环境.bat 创建 .venv，" & vbCrLf & _
           "或在已有 conda 环境里执行: pip install -r requirements.txt", _
           16, "Misaka 财务分析"
    WScript.Quit 1
End If

If Not fso.FileExists(target) Then
    MsgBox "未找到 gui\app.py，项目文件不完整：" & vbCrLf & projectRoot, _
           16, "Misaka 财务分析"
    WScript.Quit 1
End If

' --- Step 3: 启动 ---
sh.CurrentDirectory = projectRoot
On Error Resume Next
errCode = sh.Run("""" & pythonExe & """ """ & target & """", 0, False)
If errCode <> 0 Then
    MsgBox "启动失败（错误码 " & errCode & "）。" & vbCrLf & vbCrLf & _
           "请改用「启动.bat」查看详细错误信息。", _
           16, "Misaka 财务分析"
End If
