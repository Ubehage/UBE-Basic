Attribute VB_Name = "Main"
Option Explicit
Private mDummy As Long
Sub Main()
    TkStart "P18", 90
    FMain.Show: DoEvents
    Measure "Main, no worker yet"
    CallNew Boss()
End Sub
Sub Measure(ByVal Who As String)
    Dim i As Long, T As Double, S As String, A As Double, B As Double, L As Label
    Set L = FMain.lblA
    T = Timer: For i = 1 To 20000: L.Tag = i: Next i: A = Timer - T
    T = Timer: For i = 1 To 20000: S = L.Tag: Next i: B = Timer - T
    CheckIs S, "20000", "last value"
    Note ":: " & Who & ": write " & Format$(A / 20000 * 1000000, "0.0") & " us, read " & Format$(B / 20000 * 1000000, "0.0") & " us"
End Sub
Sub Own(ByVal No As Long)
    Dim i As Long
    For i = 1 To 5000: FMain.lblA.Caption = No & "." & i: Next i
End Sub
Sub Boss()
    Dim J(1 To 4) As Thread, i As Long, T As Double
    Measure "one worker"
    T = Timer
    For i = 1 To 4: Set J(i) = CallNew Own(i): Next i
    For i = 1 To 4: J(i).Wait: Next i
    Note ":: four workers, 20000 times FMain.lblA.Caption =: " & Format$((Timer - T) / 20000 * 1000000, "0.0") & " us each"
    Unload FMain
    TkDone
End Sub
