' ============================================================
'   Windows 系统提示音播放器
'   适配：Windows 10 1507 (10240) 及以上所有版本（含Win11）
'   用法：双击运行，输入编号回车即可播放
'   播放引擎：.NET SoundPlayer 同步播放 wav
'             通知中心 = NotifyIcon 气球提示（全版本兼容）
'   声音文件：均采用系统默认声音方案绑定的自带文件
' ============================================================
Option Explicit

Dim objShell, fso
Dim strMediaPath, strChoice, strMsg
Dim arrNames, arrSounds, i

Set objShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
strMediaPath = "C:\Windows\Media\"

' ---------- 声音列表（系统默认方案自带文件） ----------
arrNames = Array( _
    "叮 (默认系统提示音)", _
    "感叹 (警告提示)", _
    "错误 (程序错误)", _
    "关键停止 (严重错误)", _
    "通知中心 (真实系统通知)", _
    "U盘插上 (设备连接)", _
    "U盘拔下 (设备断开)", _
    "U盘错误 (设备失败)", _
    "UAC 提权确认", _
    "MsgBox 严重警告 (Critical)", _
    "MsgBox 感叹 (Exclamation)", _
    "MsgBox 信息 (Information)" _
)

arrSounds = Array( _
    "ding.wav", _
    "Windows Background.wav", _
    "Windows Error.wav", _
    "Windows Foreground.wav", _
    "__TOAST__", _
    "Windows Hardware Insert.wav", _
    "Windows Hardware Remove.wav", _
    "Windows Hardware Fail.wav", _
    "Windows User Account Control.wav", _
    "__MSGBOX_CRITICAL__", _
    "__MSGBOX_EXCLAMATION__", _
    "__MSGBOX_INFO__" _
)

' ---------- 主循环 ----------
Do
    strMsg = "===== 系统提示音播放器 =====" & vbCrLf & vbCrLf
    For i = 0 To UBound(arrNames)
        strMsg = strMsg & (i + 1) & ". " & arrNames(i) & vbCrLf
    Next
    strMsg = strMsg & vbCrLf & "0. 退出程序" & vbCrLf & vbCrLf & "请输入编号后回车："

    strChoice = InputBox(strMsg, "系统提示音播放器  -  Win10 1507+", "1")

    If strChoice = "" Then Exit Do

    If Not IsNumeric(strChoice) Then
        MsgBox "请输入数字编号！", vbExclamation, "输入错误"
    Else
        Dim n
        n = CInt(strChoice)
        If n = 0 Then Exit Do
        If n < 1 Or n > UBound(arrNames) + 1 Then
            MsgBox "编号超出范围（1-" & (UBound(arrNames) + 1) & "）！", vbExclamation, "输入错误"
        Else
            Call PlaySelected(arrSounds(n - 1), arrNames(n - 1))
        End If
    End If
Loop

MsgBox "已退出提示音播放器。", vbInformation, "再见"
WScript.Quit

' ============================================================
'   子过程：根据选择播放
' ============================================================
Sub PlaySelected(strSound, strDisplayName)
    If strSound = "__TOAST__" Then
        Call ShowToastNotification
    ElseIf Left(strSound, 10) = "__MSGBOX_" Then
        Dim iconType
        Select Case strSound
            Case "__MSGBOX_CRITICAL__":    iconType = vbCritical
            Case "__MSGBOX_EXCLAMATION__": iconType = vbExclamation
            Case "__MSGBOX_INFO__":         iconType = vbInformation
            Case Else:                       iconType = vbInformation
        End Select
        MsgBox "正在播放：" & strDisplayName, iconType, "系统提示音"
    Else
        Call PlayWav(strMediaPath & strSound, strDisplayName)
    End If
End Sub

' ============================================================
'   子过程：用 .NET SoundPlayer 同步播放 wav
' ============================================================
Sub PlayWav(strPath, strDisplayName)
    On Error Resume Next
    Dim cmd, ret
    cmd = "powershell -NoProfile -Command ""(New-Object Media.SoundPlayer '" & strPath & "').PlaySync()"""
    ret = objShell.Run(cmd, 0, True)

    If Err.Number <> 0 Or ret <> 0 Then
        MsgBox "无法播放：" & strDisplayName & vbCrLf & _
               "文件可能不存在或已被系统精简。", _
               vbCritical, "播放失败"
        Err.Clear
    End If
    On Error GoTo 0
End Sub

' ============================================================
'   子过程：发送系统通知（NotifyIcon 气球提示）
'   兼容 Win10 所有版本 + Win11，自动转 Toast + 播放通知音
' ============================================================
Sub ShowToastNotification()
    Dim tmpFile, ts, cmd
    tmpFile = fso.GetSpecialFolder(2) & "\ssplayer_toast.ps1"

    Set ts = fso.CreateTextFile(tmpFile, True)
    ts.WriteLine "Add-Type -AssemblyName System.Windows.Forms"
    ts.WriteLine "Add-Type -AssemblyName System.Drawing"
    ts.WriteLine "$notify = New-Object System.Windows.Forms.NotifyIcon"
    ts.WriteLine "$notify.Icon = [System.Drawing.SystemIcons]::Information"
    ts.WriteLine "$notify.BalloonTipIcon = [System.Windows.Forms.ToolTipIcon]::Info"
    ts.WriteLine "$notify.BalloonTipTitle = ""系统通知"""
    ts.WriteLine "$notify.BalloonTipText = ""这是一条来自提示音播放器的测试通知"""
    ts.WriteLine "$notify.Visible = $true"
    ts.WriteLine "$notify.ShowBalloonTip(5000)"
    ts.WriteLine "Start-Sleep -Milliseconds 5500"
    ts.WriteLine "$notify.Dispose()"
    ts.Close

    cmd = "powershell -NoProfile -ExecutionPolicy Bypass -File """ & tmpFile & """"
    objShell.Run cmd, 0, True

    On Error Resume Next
    fso.DeleteFile tmpFile
    On Error GoTo 0
End Sub
