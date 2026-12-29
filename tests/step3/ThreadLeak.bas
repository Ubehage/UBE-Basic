Attribute VB_Name = "ThreadLeak"
Option Explicit
' Many threads with their Thread objects, waited for, released while running, and ending with errors
' that a Wait takes: memory must stay flat. -d LONGRUN=1 runs ten times as many.

Private Done As Long

Sub Main(): Console.Show
    Dim k As Long, n As Long, t As Thread, u As Thread, ok As Boolean, errs As Long
#If LONGRUN Then
    n = 100000
#Else
    n = 10000
#End If
    For k = 1 To n
        Set t = CallNew Work(k)
        If k Mod 3 = 0 Then
            On Error Resume Next
            ok = t.Wait
            If Err.Number = 6 Then errs = errs + 1
            On Error GoTo 0
        ElseIf k Mod 3 = 1 Then
            Set t = Nothing           ' released while it may still run
        Else
            Set u = CallNew Work(1)
            ok = t.Wait(-1) And u.Wait
        End If
    Next
    Set t = Nothing
    Set u = Nothing
    Console.WriteLine "threads " & n & " errors taken " & errs
End Sub

Sub Work(ByVal K As Long)
    AtomicAdd Done, 1
    If K Mod 3 = 0 Then Err.Raise 6
End Sub
