Attribute VB_Name = "Main1"
' RightToLeft: the styles of every control, set in the .frm (Turned) and by code (Plain), and what follows from them (README.md).
' With the argument "show" the forms are on the screen for 14 seconds, Turned alone in the second half, else the program ends by itself.
Option Explicit
Private Declare PtrSafe Function GetWindowLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal Ms As Long)

Private Sub Look(ByVal What As String, F As Object)
    Dim c As Object, s As String
    Console.WriteLine "== " & What & ": form " & F.RightToLeft & " " & Hex$(GetWindowLongPtrW(F.hWnd, -20) And &H7000)
    For Each c In F.Controls
        If Not TypeOf c Is Menu Then
            s = c.Name & " " & c.RightToLeft
            If Not TypeOf c Is Label Then s = s & " " & Hex$(GetWindowLongPtrW(c.hWnd, -20) And &H7000) & " " & Hex$(GetWindowLongPtrW(c.hWnd, -16) And &H200 And (TypeOf c Is CheckBox Or TypeOf c Is OptionButton Or TypeOf c Is Frame))
            Console.WriteLine s
        End If
    Next
End Sub

Private Sub Turn(F As Object, ByVal Yes As Boolean)
    Dim c As Object
    For Each c In F.Controls
        If Not TypeOf c Is Menu Then c.RightToLeft = Yes
    Next
    F.RightToLeft = Yes
End Sub

' WM_HSCROLL with SB_LINERIGHT, SB_LINELEFT, SB_PAGERIGHT, SB_LEFT (Home); WM_LBUTTONDOWN and UP in the list with check boxes.
Private Sub Use(F As Object)
    Dim s As String, code As Variant, x As Variant
    F.H1.Value = 5000
    For Each code In Array(1, 0, 3, 6)
        SendMessageW F.hWnd, 276, code, F.H1.hWnd
        s = s & " " & F.H1.Value
    Next
    Console.WriteLine "scrolled:" & s
    s = ""
    For Each x In Array(8, 105)                                  ' the left end of the first item, and the right one
        F.B3.ListIndex = 1
        SendMessageW F.B3.hWnd, 513, 1, 5 * 65536 + x
        SendMessageW F.B3.hWnd, 514, 0, 5 * 65536 + x
        s = s & " " & F.B3.ListIndex & F.B3.Selected(0)
    Next
    Console.WriteLine "clicked:" & s
    Console.WriteLine "kept: " & F.T1.Text & " " & F.M1.Text & " " & F.M2.ListIndex & " " & F.B1.ListIndex & " " & F.B1.ListCount & " " & F.B3.Selected(2)
End Sub

Sub Main()
    Dim t As Single
    Console.Show
    Plain.Show
    Turned.Show
    Turned.Move Plain.Left + 1500, Plain.Top + 3500
    DoEvents
    Look "without", Plain
    Use Plain
    Look "in the .frm", Turned
    Use Turned
    Turn Plain, True
    Look "turned", Plain
    Use Plain
    If Command$ = "show" Then
        t = Timer
        Do While Timer < t + 6: DoEvents: Sleep 10: Loop
        Plain.Hide: AppActivate Turned.Caption
        Do While Timer < t + 9: DoEvents: Sleep 10: Loop
        SendKeys "%f"                                             ' (Esc or the mouse closes the menu)
        Do While Timer < t + 14: DoEvents: Sleep 10: Loop
    End If
    Turn Plain, False
    Look "and back", Plain
    Use Plain
    Unload Turned
    Unload Plain
    Console.WriteLine "end"
End Sub
