Attribute VB_Name = "ComServer"
' A server in a process of its own (the management console, mmc.exe: only for a test machine, as an administrator). The program ends while a module
' variable holds the server's object; the server must end too. Run it twice: "ComServer" and then "ComServer after".
Option Explicit
Option Console

Private mApp As Object

Private Function Servers() As Long
    Dim p As Object
    For Each p In GetObject("winmgmts:").ExecQuery("select ProcessId from Win32_Process where Name = 'mmc.exe'")
        Servers = Servers + 1
    Next
End Function

Private Function OnThread() As String
    Dim a As Object
    Set a = CreateObject("MMC20.Application")
    OnThread = TypeName(a) & " " & a.VersionMajor
End Function

Sub Main()
    Dim n As Long, t As Thread, o As Object
    Console.Show
    n = Servers()
    Console.WriteLine "servers: " & n
    If Command$ = "after" Then Exit Sub
    Set mApp = CreateObject("MMC20.Application")
    Console.WriteLine TypeName(mApp) & " " & mApp.VersionMajor & ", documents " & mApp.Document.Views.Count
    Console.WriteLine "servers more: " & Servers() - n
    Set o = CreateObject("MMC20.Application")
    Console.WriteLine "Is: " & (o Is mApp) & (o Is o.Document.Application) & (mApp Is mApp.Document.Application)
    Set o = Nothing
    Set t = CallNew OnThread()
    t.Wait: Console.WriteLine "a thread: " & t.Result
    On Error Resume Next
    mApp.Nowhere: Console.WriteLine "an error: " & Err.Number & " " & Err.Description
End Sub
