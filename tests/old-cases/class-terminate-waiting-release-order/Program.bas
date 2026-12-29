'A recursion to error 28 whose handler, with the stack nearly used up, lets the last references to two objects go, the
'first released first; each holds a smaller object. With "fail" the second one's Class_Terminate raises an error.
Option Explicit

Dim O As Big
Dim O2 As Big

Sub R(ByVal N As Long)
  On Error GoTo H
  R N + 1
  Exit Sub
H:
  If Err.Number = 28 Then
    Console.WriteLine "28"
    Set O = Nothing
    Set O2 = Nothing
    Console.WriteLine "after"
  End If
End Sub

Sub Main()
  Console.Show
  Set O = New Big
  O.Tag = "1"
  Set O.Kid = New Small
  O.Kid.Tag = "k1"
  Set O2 = New Big
  O2.Tag = "2"
  O2.Fail = (Command$ = "fail")
  Set O2.Kid = New Small
  O2.Kid.Tag = "k2"
  R 1
  Console.WriteLine "back"
  Console.WriteLine "end"
End Sub
