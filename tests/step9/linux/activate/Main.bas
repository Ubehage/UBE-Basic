Attribute VB_Name = "MainA"
' AppActivate with the captions of the program's own forms, without any wait after Show. expected.txt is what VB6's program writes.
Option Explicit

#If Win32 Then
Private Declare Sub keybd_event Lib "user32" (ByVal Key As Byte, ByVal Scan As Byte, ByVal Flags As Long, ByVal Extra As Long)
#End If
Private mFile As Integer

Public Sub Main()
    Dim b As FA, c As FA
    mFile = FreeFile
    Open App.Path & "/results.txt" For Output As #mFile
#If Win32 Then
    keybd_event 18, 0, 0, 0: keybd_event 18, 0, 2, 0          ' (Windows lets only a program that has had a key come to the front)
#End If
    Try "before any form", "First form"
    FA.Show
    Try "right after Show", "First form"
    SendKeys "one"
    Pump 500
    Print #mFile, "keys: [" & FA.T1.Text & "]"
    Set b = New FA
    b.Caption = "Second form"
    b.Show
    Try "the first of two", "First form"
    Try "the second, by its first letters", "second"
    Try "the second, by its last letters", "ond form"
    b.Caption = "Other name"
    Try "right after a new Caption", "Other name"
    Try "by the old one", "Second form"
    SendKeys "two"
    Pump 500
    Print #mFile, "keys: [" & FA.T1.Text & "] [" & b.T1.Text & "]"
    Set c = New FA
    c.Caption = "Third form"
    Load c
    Try "a form that is loaded only", "Third form"
    c.Show
    Unload b
    Try "a form that is unloaded", "Other name"
    Try "the third", "Third form"
    SendKeys "three"
    Pump 500
    Print #mFile, "keys: [" & FA.T1.Text & "] [" & c.T1.Text & "]"
    If Trim$(Command$) = "show" Then Pump 3000
    Unload c
    Unload FA
    Close #mFile
End Sub

Private Sub Try(ByVal What As String, ByVal Title As String)
    Dim s As String
    On Error Resume Next
    AppActivate Title
    s = What & ": error " & Err.Number
    Err.Clear
    If What <> "right after Show" Then Pump 300               ' (there the keys come next; ActiveForm changes with the focus events)
    If What <> "right after Show" Then s = s & ", active " & Screen.ActiveForm.Caption
    If Err.Number <> 0 Then s = s & "(none)"
    Print #mFile, s
End Sub

Private Sub Pump(ByVal Milliseconds As Long)
    Dim t As Single
    t = Timer
    Do While Timer < t + Milliseconds / 1000: DoEvents: Loop
End Sub
