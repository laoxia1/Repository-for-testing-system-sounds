' ============================================================
'   Windows 系统提示音播放器（Win8 专属版）
'   适配：Windows 8 / 8.1
'   第5项：WinRT Toast 通知（完整桌面应用 AppID 注册方案）
'          开始菜单注册 AppUserModelID → 发送原生 Toast
'          Win8 原生深蓝色 Toast，从右上角滑入
'   播放引擎：.NET SoundPlayer 同步播放 wav
' ============================================================
Option Explicit

Dim objShell, fso
Dim strMediaPath, strChoice, strMsg
Dim arrNames, arrSounds, i

Set objShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
strMediaPath = "C:\Windows\Media\"

' ---------- 声音列表 ----------
arrNames = Array( _
    "叮 (默认系统提示音)", _
    "感叹 (警告提示)", _
    "错误 (程序错误)", _
    "关键停止 (严重错误)", _
    "DVD已插上 (Win8深蓝Toast)", _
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
    "__TOAST_DVD__", _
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
    strMsg = "===== 系统提示音播放器 (Win8版) =====" & vbCrLf & vbCrLf
    For i = 0 To UBound(arrNames)
        strMsg = strMsg & (i + 1) & ". " & arrNames(i) & vbCrLf
    Next
    strMsg = strMsg & vbCrLf & "0. 退出程序" & vbCrLf & vbCrLf & "请输入编号后回车："

    strChoice = InputBox(strMsg, "系统提示音播放器  -  Win8 专属版", "1")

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
    If strSound = "__TOAST_DVD__" Then
        Call ShowDvdToast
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
'   子过程：Win8 原生 WinRT Toast — 模拟 DVD 已插上
'   完整桌面应用方案（修复版）：
'   1. 在开始菜单创建快捷方式并注册 AppUserModelID
'      （IPersistFile 含 GetClassID，保存后 SHChangeNotify 刷新）
'   2. 设置当前进程 AppID
'   3. GetTemplateContent 构造 Toast，调用 Windows.UI.Notifications 发送
'   4. 等待显示后清理快捷方式
'   Win8/8.1 上显示为深蓝色 Toast，从右上角滑入
' ============================================================
Sub ShowDvdToast()
    Dim tmpFile, ts, cmd
    tmpFile = fso.GetSpecialFolder(2) & "\ssplayer_dvd.ps1"

    Set ts = fso.CreateTextFile(tmpFile, True)
    ts.WriteLine "$AppID = ""SystemSoundPlayer.DVDNotify"""
    ts.WriteLine "Add-Type -TypeDefinition @"""
    ts.WriteLine "using System; using System.Runtime.InteropServices; using System.Text;"
    ts.WriteLine "[ComImport][Guid(""00021401-0000-0000-C000-000000000046"")] public class ShellLinkObject { }"
    ts.WriteLine "[ComImport][InterfaceType(ComInterfaceType.InterfaceIsIUnknown)][Guid(""000214F9-0000-0000-C000-000000000046"")] public interface IShellLinkW { void GetPath([Out,MarshalAs(UnmanagedType.LPWStr)]StringBuilder pszFile,int cch,IntPtr pfd,uint fFlags); void GetIDList(out IntPtr ppidl); void SetIDList(IntPtr pidl); void GetDescription([Out,MarshalAs(UnmanagedType.LPWStr)]StringBuilder pszName,int cch); void SetDescription([MarshalAs(UnmanagedType.LPWStr)]string pszName); void GetWorkingDirectory([Out,MarshalAs(UnmanagedType.LPWStr)]StringBuilder pszDir,int cch); void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)]string pszDir); void GetArguments([Out,MarshalAs(UnmanagedType.LPWStr)]StringBuilder pszArgs,int cch); void SetArguments([MarshalAs(UnmanagedType.LPWStr)]string pszArgs); void GetHotkey(out short pwHotkey); void SetHotkey(short wHotkey); void GetIconLocation([Out,MarshalAs(UnmanagedType.LPWStr)]StringBuilder pszIconPath,int cch,out int piIcon); void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)]string pszIconPath,int iIcon); void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)]string pszPathRel,uint dwReserved); void Resolve(IntPtr hwnd,uint fFlags); void SetPath([MarshalAs(UnmanagedType.LPWStr)]string pszFile); }"
    ts.WriteLine "[ComImport][InterfaceType(ComInterfaceType.InterfaceIsIUnknown)][Guid(""45E2B4AE-B1C3-11D0-B92F-00A0C90312E1"")] public interface IShellLinkDataList { void AddDataBlock(IntPtr pDataBlock); void GetDataBlock(uint dwSig,out IntPtr ppDataBlock); void RemoveDataBlock(uint dwSig); void GetFlags(out uint pdwFlags); void SetFlags(uint dwFlags); }"
    ts.WriteLine "[StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)] public struct AppUserModelIDDataBlock { public uint cbSize; public uint dwSignature; [MarshalAs(UnmanagedType.ByValTStr,SizeConst=256)] public string AppID; }"
    ts.WriteLine "[ComImport][InterfaceType(ComInterfaceType.InterfaceIsIUnknown)][Guid(""0000010B-0000-0000-C000-000000000046"")] public interface IPersistFile { void GetClassID(out Guid pClassID); void IsDirty(); void Load([MarshalAs(UnmanagedType.LPWStr)]string pszFileName,uint dwMode); void Save([MarshalAs(UnmanagedType.LPWStr)]string pszFileName,[MarshalAs(UnmanagedType.Bool)]bool fRemember); void SaveCompleted([MarshalAs(UnmanagedType.LPWStr)]string pszFileName); void GetCurFile([MarshalAs(UnmanagedType.LPWStr)]out string ppszFileName); }"
    ts.WriteLine "public class Win32Shell { [DllImport(""shell32.dll"")] public static extern void SHChangeNotify(uint wEventId,uint uFlags,IntPtr dwItem1,IntPtr dwItem2); }"
    ts.WriteLine "public class ShortcutHelper { public static void CreateShortcutWithAppID(string shortcutPath,string targetPath,string appID) { ShellLinkObject link=new ShellLinkObject(); IShellLinkW shellLink=(IShellLinkW)link; shellLink.SetPath(targetPath); shellLink.SetWorkingDirectory(System.IO.Path.GetDirectoryName(targetPath)); IShellLinkDataList dataList=(IShellLinkDataList)link; AppUserModelIDDataBlock block=new AppUserModelIDDataBlock(); block.cbSize=(uint)Marshal.SizeOf(typeof(AppUserModelIDDataBlock)); block.dwSignature=0xA000000C; block.AppID=appID; IntPtr ptr=Marshal.AllocHGlobal(Marshal.SizeOf(block)); Marshal.StructureToPtr(block,ptr,false); dataList.AddDataBlock(ptr); Marshal.FreeHGlobal(ptr); IPersistFile persistFile=(IPersistFile)link; persistFile.Save(shortcutPath,true); Marshal.ReleaseComObject(link); Win32Shell.SHChangeNotify(0x08000000,0,IntPtr.Zero,IntPtr.Zero); } }"
    ts.WriteLine """@"
    ts.WriteLine "$startMenu = [Environment]::GetFolderPath(""StartMenu"") + ""\Programs"""
    ts.WriteLine "$shortcutPath = Join-Path $startMenu ""SystemSoundPlayer.lnk"""
    ts.WriteLine "$psPath = Join-Path $env:SystemRoot ""System32\WindowsPowerShell\v1.0\powershell.exe"""
    ts.WriteLine "[ShortcutHelper]::CreateShortcutWithAppID($shortcutPath, $psPath, $AppID)"
    ts.WriteLine "Start-Sleep -Milliseconds 500"
    ts.WriteLine "Add-Type -TypeDefinition @""using System; using System.Runtime.InteropServices; public class PAppId { [DllImport(""shell32.dll"")] public static extern void SetCurrentProcessExplicitAppUserModelID([MarshalAs(UnmanagedType.LPWStr)]string AppID); }""@"
    ts.WriteLine "[PAppId]::SetCurrentProcessExplicitAppUserModelID($AppID)"
    ts.WriteLine "Add-Type -AssemblyName System.Runtime.WindowsRuntime"
    ts.WriteLine "[void][Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType = WindowsRuntime]"
    ts.WriteLine "[void][Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime]"
    ts.WriteLine "$template = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent([Windows.UI.Notifications.ToastTemplateType]::ToastText02)"
    ts.WriteLine "$texts = $template.GetElementsByTagName(""text"")"
    ts.WriteLine "$texts.Item(0).AppendChild($template.CreateTextNode(""DVD 驱动器 (D:) IR5_CPRA_X64FREV_ZH-CN"")) | Out-Null"
    ts.WriteLine "$texts.Item(1).AppendChild($template.CreateTextNode(""点击选择要对此光盘执行的操作。"")) | Out-Null"
    ts.WriteLine "$toast = New-Object Windows.UI.Notifications.ToastNotification $template"
    ts.WriteLine "[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($AppID).Show($toast)"
    ts.WriteLine "Start-Sleep -Milliseconds 5500"
    ts.WriteLine "Remove-Item $shortcutPath -Force -ErrorAction SilentlyContinue"
    ts.Close

    cmd = "powershell -NoProfile -ExecutionPolicy Bypass -File """ & tmpFile & """"
    objShell.Run cmd, 0, True

    On Error Resume Next
    fso.DeleteFile tmpFile
    On Error GoTo 0
End Sub
