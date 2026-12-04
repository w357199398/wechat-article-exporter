' 后台启动托盘快捷键助手：无 cmd 窗口，托盘运行
Option Explicit
Dim shell, fso, here, pyw, script, exec, firstLine
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
here = fso.GetParentFolderName(WScript.ScriptFullName)
script = here & "\wechat2word\hotkey_helper.py"

' 动态查找 pythonw.exe（隐藏窗口执行 where），取第一个匹配
pyw = ""
On Error Resume Next
Set exec = shell.Exec("cmd /c where pythonw")
Do While Not exec.StdOut.AtEndOfStream
    firstLine = Trim(exec.StdOut.ReadLine())
    If firstLine <> "" And LCase(Right(firstLine, 11)) = "pythonw.exe" Then
        pyw = firstLine
        Exit Do
    End If
Loop
On Error GoTo 0
If pyw = "" Then pyw = "pythonw.exe"

shell.CurrentDirectory = here
' 第三个参数 False = 不等待；窗口样式 0 = 隐藏
shell.Run """" & pyw & """ """ & script & """", 0, False
