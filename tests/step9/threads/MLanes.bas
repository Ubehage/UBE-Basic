Attribute VB_Name = "MLanes"
' An MDI form and its children that several threads make, use and close (compiler/DESIGN.md "Forms and threads"). See README.md.
Option Explicit

Private mGate As New Collection
Private mGood As Long, mBad As Long, mEvents As Long, mStay As New Collection

Private Sub Say(ByVal Text As String)
    SyncLock mGate
        Open "Lanes.txt" For Append As #1
        Print #1, Text
        Close #1
    End SyncLock
End Sub

Private Sub Check(ByVal Title As String, ByVal Got As Variant, ByVal Wanted As Variant)
    SyncLock mGate
        If CStr(Got) = CStr(Wanted) Then mGood = mGood + 1 Else mBad = mBad + 1: Say "WRONG " & Title & ": " & Got & " and not " & Wanted
    End SyncLock
End Sub

Public Sub AddOne()
    SyncLock mGate
        mEvents = mEvents + 1
    End SyncLock
End Sub

' A child of its own, which stays when Number is not 0.
Public Sub Lane(ByVal Number As Long)
    Dim f As FLane, i As Long
    On Error GoTo Failed
    Set f = New FLane
    f.Caption = "Lane " & Number
    f.Show
    f.AutoRedraw = True
    For i = 1 To 40
        f.Line (100 + i * 80, 600)-(3500 - i * 80, 1700), QBColor(1 + Number)
        f.Text1.Text = Number & " at " & i
    Next
    Check "text", f.Text1.Text, Number & " at 40"
    If Number = 0 Then
        Unload f
    Else
        SyncLock mStay
            mStay.Add f
        End SyncLock
    End If
    Exit Sub
Failed:
    Check "lane " & Number, Err.Number & " " & Err.Description, ""
End Sub

Public Sub Work()
    Dim t(1 To 6) As Thread, i As Long, k As Long, f As FLane
    On Error GoTo Failed
    FFrame.Show
    For i = 1 To 6: Set t(i) = CallNew Lane(i): Next
    For k = 1 To 5: Lane 0: Next
    For i = 1 To 6: t(i).Wait: Next
    Check "children", mStay.Count, 6
    Check "forms", Forms.Count, 7
    FFrame.Arrange vbTileHorizontal
    k = 0
    For Each f In mStay
        f.SetFocus
        If FFrame.ActiveForm Is f Then k = k + 1
    Next
    Check "each was the active one", k, 6
    Set f = mStay(1)
    f.WindowState = vbMaximized
    Check "maximized", f.WindowState, 2
    f.WindowState = vbNormal
    FFrame.Arrange vbTileHorizontal
    If InStr(Command$, "stay") > 0 Then Sleep1 8
    Set f = Nothing
    Unload FFrame
    Check "all closed", Forms.Count, 0
    Check "Load and Unload", mEvents, 22
    Exit Sub
Failed:
    Check "Work", Err.Number & " " & Err.Description, ""
End Sub

Private Sub Sleep1(ByVal Seconds As Single)
    Dim x As Single
    x = Timer
    Do While Timer - x < Seconds: DoEvents: Loop
End Sub

' Lanes main: the windows are the first thread's, which is in DoEvents; else the library's thread has them and the first one waits.
Sub Main()
    Dim t As Thread, w As Single
    Open "Lanes.txt" For Output As #1
    Close #1
    If InStr(Command$, "main") > 0 Then w = 1: Load FFrame: Unload FFrame      ' (it has had a form: they come back to it)
    Set t = CallNew Work
    If w > 0 Then
        Do While t.Running: DoEvents: Loop
    End If
    t.Wait
    Say "good " & mGood & ", wrong " & mBad
End Sub
