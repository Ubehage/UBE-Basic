Attribute VB_Name = "Timers"
' Windows' timers for the Timer controls. A tick may still come after its timer was stopped: only the ones that run are known here.
Option Explicit

Private PerFormThread mBox() As LongLong        ' the control of timer i, 0 when it does not run
Private PerFormThread mCount As Long            ' numbers used so far (from 1)

Public Function StartTimer(ByVal Box As Control, ByVal Wait As Long) As Long
    If mCount = 0 Then ReDim mBox(0 To 15)
    If mCount = UBound(mBox) Then ReDim Preserve mBox(0 To mCount * 2 + 1)
    ' (a new number for each start, until many have been used: then the first free one)
    StartTimer = mCount + 1
    If mCount > 1000 Then
        For StartTimer = 1 To mCount
            If mBox(StartTimer) = 0 Then Exit For
        Next
    End If
    If StartTimer > mCount Then mCount = StartTimer
    mBox(StartTimer) = ObjPtr(Box)
    If Win32.SetTimer(MainWindow, StartTimer, Wait, AddressOf TimerProc) = 0 Then RaiseNumber 7
End Function

Public Sub StopTimer(ByVal Id As Long)
    Win32.KillTimer MainWindow, Id
    mBox(Id) = 0
End Sub

Private Sub TimerProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal Id As LongPtr, ByVal When As Long)
    Dim c As Control
    If Id < 1 Or Id > mCount Then Exit Sub
    Set c = ControlAt(mBox(Id))
    If ProjectCarried Then
        If Not c Is Nothing Then TickCarried c
    Else
        If Not c Is Nothing Then c.Tick
    End If
End Sub

' (the form stays this thread's until the event is over, also when it is unloaded in it)
Private Sub TickCarried(ByVal C As Control)
    Dim used(0 To USE_TOP) As LongLong, f As Form
    Set f = FormObject(C.FormAddress)
    UseForm VarPtr(used(0)), ObjPtr(f.RealForm)
    C.Tick
    FormUsed VarPtr(used(0))
End Sub
