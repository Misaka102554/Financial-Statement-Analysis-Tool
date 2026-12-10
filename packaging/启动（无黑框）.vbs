' =====================================================================
'  财务分析工具 · 静默启动（无黑色控制台窗口）
'  自动探测 .venv / py launcher / python 命令
' =====================================================================

Option Explicit

Dim fso, sh, scriptDir, projectRoot, target, logPath
Dim pythonExe, cmdLine, errCode

Set fso = CreateObject("Scripting.FileSystemObject")
Set sh  = CreateObject("WScript.Shell")

scriptDir   = fso.GetParentFolderName(WScript.ScriptFullName)
projectRoot = fso.GetParentFolderName(scriptDir)
target      = fso.BuildPath(projectRoot, "gui\app.py")
logPath     = fso.BuildPath(projectRoot, "runtime_error.log")

' Step 1: 项目根 .venv
pythonExe = ""
If fso.FileExists(fso.BuildPath(projectRoot, ".venv\Scripts\pythonw.exe")) Then
    pythonExe = fso.BuildPath(projectRoot, ".venv\Scripts\pythonw.exe")
ElseIf fso.FileExists(fso.BuildPath(projectRoot, ".venv\Scripts\python.exe")) Then
    pythonExe = fso.BuildPath(projectRoot, ".venv\Scripts\python.exe")
End If

If pythonExe = "" Then
    ' Step 2: 探测 py launcher 或 python 命令能 import PySide6 的
    Dim candidates(2)
    candidates(0) = "py -3 -c ""import PySide6"" >nul 2>&1"
    candidates(1) = "python -c ""import PySide6"" >nul 2>&1"
    Dim i, exeCandidate
    For i = 0 To UBound(candidates)
        errCode = sh.Run("cmd /c " & """" & candidates(i) & """", 0, True)
        If errCode = 0 Then
            If InStr(candidates(i), "py -3") > 0 Then
                pythonExe = "py -3"
            Else
                pythonExe = "python"
            End If
            Exit For
        End If
    Next
End If

If pythonExe = "" Then
    MsgBox "找不到可用的 Python 环境（需要 PySide6）。" & vbCrLf & vbCrLf & _
           "首次使用请双击 packaging\安装环境.bat 完成依赖安装，" & vbCrLf & _
           "或改用「启动.bat」查看详细错误。", _
           16, "财务分析工具"
    WScript.Quit 1
End If

If Not fso.FileExists(target) Then
    MsgBox "未找到 gui\app.py，项目文件不完整：" & vbCrLf & projectRoot, _
           16, "财务分析工具"
    WScript.Quit 1
End If

' 用 cmd /c 包一层，把错误输出重定向到日志
cmdLine = "cmd /c " & _
          """" & """" & pythonExe & """" & " " & _
          """" & target & """" & " 2>" & _
          """" & logPath & """" & """"

sh.CurrentDirectory = projectRoot
On Error Resume Next
sh.Run cmdLine, 0, False
errCode = Err.Number
On Error GoTo 0

If errCode <> 0 Then
    MsgBox "启动失败（错误码 " & errCode & "）。" & vbCrLf & vbCrLf & _
           "请改用「启动.bat」查看详细错误。", _
           16, "财务分析工具"
End If
