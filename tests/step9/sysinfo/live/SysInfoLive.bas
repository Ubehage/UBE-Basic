Attribute VB_Name = "SysInfoLive"
' Writes every event of a SysInfo with its time, to the console and to the file SysInfoLive.txt in the current folder.
'   SysInfoLive SECONDS [form] [deny] [drop:EVENT] [props] [thread]
' form: with a window (its own QueryUnload and Unload are written too); deny: says Cancel; drop: lets go of the object in that event;
' props: writes the properties every second; thread: the object lives on another thread.
Option Explicit
Private mStart As Double
Private mForm As Boolean

Public Sub Note(ByVal Text As String)
    Dim s As String
    s = Format$(Now, "hh:nn:ss") & " " & Text
    Console.WriteLine s
    Open "SysInfoLive.txt" For Append As #1
    Print #1, s
    Close #1
    If mForm Then LiveForm.Box.Text = LiveForm.Box.Text & s & vbCrLf
End Sub

Sub Main()
    Dim p() As String, t As Thread
    Console.Show
    p = Split(Command$ & " ", " ")
    If InStr(Command$, "thread") > 0 Then
        Set t = CallNew Run(Val(p(0)), Command$)
        t.Wait
    Else
        If InStr(Command$, "form") > 0 Then LiveForm.Show: mForm = True
        Run Val(p(0)), Command$
        If mForm Then mForm = False: Unload LiveForm
    End If
    Note "end"
End Sub

Private Sub Run(ByVal Seconds As Double, ByVal How As String)
    Dim w As Watcher, last As Double, x As String, was As String, u As Double
    Set w = New Watcher
    w.Deny = InStr(How, "deny") > 0
    If InStr(How, "drop:") > 0 Then w.DropAt = Split(Mid$(How, InStr(How, "drop:") + 5) & " ", " ")(0)
    Set w.S = New SysInfo
    Note "start"
    last = Now + Seconds / 86400
    Do While Now < last
        DoEvents
        u = u + 1
        If InStr(How, "props") > 0 And Not w.S Is Nothing Then
            x = "AC " & w.S.ACStatus & " battery " & w.S.BatteryStatus & " " & w.S.BatteryLifePercent & "% " & w.S.BatteryLifeTime & " s of " & w.S.BatteryFullTime & _
                ", system " & w.S.OSPlatform & " " & w.S.OSVersion & " " & w.S.OSBuild
            If x <> was Then Note x: was = x
        End If
        Pause 20
    Loop
End Sub

#If Win64 And Not Linux Then
Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)
Private Sub Pause(ByVal Milliseconds As Long)
    Sleep Milliseconds
End Sub
#Else
Private Declare Function usleep Lib "libc.so.6" (ByVal Microseconds As Long) As Long
Private Sub Pause(ByVal Milliseconds As Long)
    usleep Milliseconds * 1000
End Sub
#End If
