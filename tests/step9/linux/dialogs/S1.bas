Attribute VB_Name = "S1"
' Six threads show 25 boxes each at the same time; Enter is pressed again and again from outside.
Option Explicit
Option Console
Private mDone As Long
Sub Main()
    Dim t(0 To 5) As Thread, i As Long
    Console.Show
    For i = 0 To 5: Set t(i) = CallNew Many(i): Next
    For i = 0 To 5: t(i).Wait: Next
    Console.WriteLine "boxes " & mDone
    If Command$ <> "" Then AppActivate "zen e", True: Console.WriteLine "activated"
End Sub
Sub Many(ByVal Which As Long)
    Dim i As Long, s As String
    For i = 1 To 25
        If i Mod 5 = 0 Then
            s = InputBox("Thread " & Which, , "text " & i)
            If s <> "text " & i Then Console.WriteLine "WRONG " & s
        ElseIf MsgBox("Thread " & Which & ", box " & i, vbYesNo + (i Mod 4 + 1) * 16) <> vbYes Then
            Console.WriteLine "WRONG"
        End If
        AtomicAdd mDone, 1
    Next
End Sub
