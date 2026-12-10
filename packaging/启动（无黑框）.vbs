' =====================================================================
'  Misaka 财务分析 · 静默启动（无黑色控制台窗口）
'  会自动探测 .venv 内的 pythonw.exe；未找到则提示先运行 安装环境.bat
' =====================================================================

Option Explicit

Dim fso, sh, scriptDir, projectRoot, target, logPath
Dim pythonExe, cmdLine, errCode, envPath

Set fso = CreateObject("Scripting.FileSystemObject")
Set sh  = CreateObject("WScript.Shell")

scriptDir   = fso.GetParentFolderName(WScript.ScriptFullName)
projectRoot = fso.GetParentFolderName(scriptDir)
target      = fso.BuildPath(projectRoot, "gui\app.py")
logPath     = fso.BuildPath(projectRoot, "runtime_error.log")

' Step 1: 项目根 .venv\Scripts\pythonw.exe （安装环境.bat 建好的）
pythonExe = ""
envPath = fso.BuildPath(projectRoot, ".venv\Scripts")
If fso.FileExists(fso.BuildPath(envPath, "pythonw.exe")) Then
    pythonExe = fso.BuildPath(envPath, "pythonw.exe")
ElseIf fso.FileExists(fso.BuildPath(envPath, "python.exe")) Then
    pythonExe = fso.BuildPath(envPath, "python.exe")
End If

If pythonExe = "" Then
    MsgBox "找不到 Python 环境。" & vbCrLf & vbCrLf & _
           "请先双击 packaging\安装环境.bat 完成依赖安装，" & vbCrLf & _
           "安装完成后再次双击本文件即可正常启动。", _
           16, "Misaka 财务分析"
    WScript.Quit 1
End If

If Not fso.FileExists(target) Then
    MsgBox "未找到 gui\app.py，项目文件不完整：" & vbCrLf & projectRoot, _
           16, "Misaka 财务分析"
    WScript.Quit 1
End If

' 启动（pythonw 本身就无控制台，直接 Run 即可）
sh.CurrentDirectory = projectRoot
On Error Resume Next
errCode = sh.Run("""" & pythonExe & """ """ & target & """", 0, False)
If errCode <> 0 Then
    MsgBox "启动失败（错误码 " & errCode & "）。" & vbCrLf & vbCrLf & _
           "请改用「启动.bat」查看详细错误信息。", _
           16, "Misaka 财务分析"
End If
