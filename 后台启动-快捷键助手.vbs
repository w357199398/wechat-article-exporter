' 后台启动托盘快捷键助手：无 cmd 窗口，托盘运行
Option Explicit
Dim shell, fso, here, script, pyw, exec, line, candidate, chk
Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
here = fso.GetParentFolderName(WScript.ScriptFullName)
script = here & "\wechat2word\hotkey_helper.py"

' 逐个候选 pythonw 检测依赖（隐藏窗口），选第一个能 import docx,bs4 的，
' 避免选到没装依赖的 Python 导致导出失败。
pyw = ""
On Error Resume Next
Set exec = shell.Exec("cmd /c where pythonw")
Do While Not exec.StdOut.AtEndOfStream
    line = Trim(exec.StdOut.ReadLine())
    If line <> "" And LCase(Right(line, 11)) = "pythonw.exe" Then
        candidate = line
        Set chk = shell.Exec("""" & candidate & """ -c ""import docx,bs4""")
        chk.StdOut.ReadAll
        chk.StdErr.ReadAll
        Do While chk.Status = 0
            WScript.Sleep 50
        Loop
        If chk.ExitCode = 0 Then
            pyw = candidate
            Exit Do
        End If
    End If
Loop
On Error GoTo 0
If pyw = "" Then pyw = "pythonw.exe"

shell.CurrentDirectory = here
' 第三个参数 False = 不等待；窗口样式 0 = 隐藏
shell.Run """" & pyw & """ """ & script & """", 0, False
