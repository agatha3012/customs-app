' =============================================
'  报关辅助系统 Customs App v2.0 后台启动器
'  双击此文件在后台启动服务器并打开浏览器
' =============================================

Dim WshShell : Set WshShell = CreateObject("WScript.Shell")

' 设置工作目录
WshShell.CurrentDirectory = "C:\Users\LY\customs-app"

' 检查 node.exe 是否存在
Dim fso : Set fso = CreateObject("Scripting.FileSystemObject")
If Not fso.FileExists("C:\Program Files\nodejs\node.exe") Then
    MsgBox "错误：找不到 Node.js！" & vbCrLf & vbCrLf & _
           "预期路径：C:\Program Files\nodejs\node.exe" & vbCrLf & vbCrLf & _
           "请确认 Node.js 已正确安装。", 16, "报关辅助系统 - 启动失败"
    WScript.Quit 1
End If

' 方式1：调用 start.bat 启动（更可靠）
Dim batPath : batPath = "C:\Users\LY\customs-app\start.bat"
If fso.FileExists(batPath) Then
    ' 使用 cmd /c 运行 bat，隐藏窗口，不等待
    WshShell.Run "cmd /c """ & batPath & """", 0, False
End If
