' =====================================================================
'  Misaka 财务分析 · 静默启动（无黑色控制台窗口）
'  本文件是启动.bat 的静默封装：隐藏控制台窗口，其余逻辑全部复用 bat
' =====================================================================

Option Explicit

Dim fso, sh, scriptDir, projectRoot, batPath, errCode

Set fso = CreateObject("Scripting.FileSystemObject")
Set sh  = CreateObject("WScript.Shell")

scriptDir   = fso.GetParentFolderName(WScript.ScriptFullName)
projectRoot = fso.GetParentFolderName(scriptDir)
batPath     = fso.BuildPath(scriptDir, "启动.bat")

If Not fso.FileExists(batPath) Then
    MsgBox "找不到启动脚本：" & vbCrLf & batPath & vbCrLf & vbCrLf & "请确认 packaging\启动.bat 存在。", _
           16, "Misaka 财务分析"
    WScript.Quit 1
End If

sh.CurrentDirectory = projectRoot
On Error Resume Next
errCode = sh.Run("""" & batPath & """", 0, False)
If errCode <> 0 Then
    MsgBox "启动失败（错误码 " & errCode & "）。" & vbCrLf & vbCrLf & _
           "请直接双击「启动.bat」查看详细错误信息。", _
           16, "Misaka 财务分析"
End If
