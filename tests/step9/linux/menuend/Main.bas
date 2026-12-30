Attribute VB_Name = "MainEnd"
' How an open menu ends when something else than the user ends it. One run for each way (the argument); it adds its lines to results.txt.
' plain, bar, sub, popup, box, modal: the program waits to be ended by a signal. The others end by themselves. Without one: see run.sh.
Option Explicit

#If Win32 Then
Private Declare Sub keybd_event Lib "user32" (ByVal Key As Byte, ByVal Scan As Byte, ByVal Flags As Long, ByVal Extra As Long)
#End If
Public Mode As String

Public Sub Main()
    Dim t As Single, f As FEnd
    Mode = LCase$(Trim$(Command$))
    If Mode = "taker" Then Taker: Exit Sub
    Say Mode
    FEnd.Show
    Pump 300
#If Win32 Then
    keybd_event 18, 0, 0, 0: keybd_event 18, 0, 2, 0          ' (Windows lets only a program that has had a key come to the front)
#End If
    AppActivate FEnd.Caption
    Pump 700
    FEnd.Early.Enabled = True: FEnd.Late.Enabled = True
    Select Case Mode
    Case "bar", "box", "unload", "esc", "away": SendKeys "%f"
    Case "sub", "unloadsub": SendKeys "%fm"
    Case "popup", "unloadpopup": FEnd.PopupMenu FEnd.mnuFile: Say "  PopupMenu is over"
    Case "modal"
        FEnd.Early.Enabled = False
        Set f = New FEnd
        f.Early.Enabled = True
        f.Show vbModal
        Say "  Show is over"
    End Select
    ' a DoEvents that takes long is one that a menu runs in
    t = Timer
    Do While Forms.Count > 0 And Timer < t + 4
        If Slow() Then Say "  DoEvents came back from the menu"
    Loop
    Say "  at the end: " & Forms.Count & " forms"
    If Forms.Count > 0 Then Unload FEnd
End Sub

Private Function Slow() As Boolean
    Dim t As Single
    t = Timer
    DoEvents
    Slow = Timer > t + 0.5
End Function

Private Sub Pump(ByVal Milliseconds As Long)
    Dim t As Single
    t = Timer
    Do While Timer < t + Milliseconds / 1000: DoEvents: Loop
End Sub

' Another program that takes the keys for two seconds.
Private Sub Taker()
    FEnd.Caption = "Taker"
    FEnd.Move 9000, 5000
    FEnd.Show
    On Error Resume Next
    AppActivate "Taker"
    Pump 2000
    Mode = ""
    Unload FEnd
End Sub

Public Sub Say(ByVal Text As String)
    Dim n As Integer
    If Mode = "taker" Or Mode = "" Then Exit Sub
    n = FreeFile
    Open App.Path & "/results.txt" For Append As #n
    Print #n, Text
    Close #n
End Sub
