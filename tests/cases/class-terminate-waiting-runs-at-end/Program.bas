'A recursion to error 28 whose handler, with the stack nearly used up, lets the last reference to an object go; back in
'Main nothing lets go of a reference any more.
Option Explicit

Dim O As Big

Sub R(ByVal N As Long)
  On Error GoTo H
  R N + 1
  Exit Sub
H:
  If Err.Number = 28 Then
    Console.WriteLine "28 at " & (N > 1000)
    Set O = Nothing
    Console.WriteLine "after"
  End If
End Sub

Sub Main()
  Console.Show
  Set O = New Big
  R 1
End Sub
