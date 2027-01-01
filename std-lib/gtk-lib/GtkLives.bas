Attribute VB_Name = "GtkLives"
' What the controls of GTK share that the IDE's designer shows (GtkSpot.cls). Only a program made with -live has it.
Option Explicit

Private mStage As GtkStage

' The form that they all stand on. Error 53 when GTK is not there.
Public Function StageNow() As GtkStage
    Dim s As GtkStage
    If mStage Is Nothing Then
        Set s = New GtkStage
        s.Raise
        Set mStage = s
    End If
    Set StageNow = mStage
End Function

Public Function SameBytes(a() As Byte, b() As Byte) As Boolean
    Dim p As LongLong, q As LongLong, n As LongLong, k As LongLong
    If UBound(a) <> UBound(b) Then Exit Function
    p = VarPtr(a(0)): q = VarPtr(b(0)): n = UBound(a) + 1
    ' (pixels: always a multiple of 4)
    For k = 0 To n - 4 Step 4
        If MemLong(p + k) <> MemLong(q + k) Then Exit Function
    Next
    SameBytes = True
End Function
