'A recursion to error 28 whose handler, with the stack nearly used up, lets the last reference to a chain of 300000
'objects go, each holding the next; back in Main another object ends.
Option Explicit

Public Count As Long
Dim O As Node

Sub R(ByVal N As Long)
  On Error GoTo H
  R N + 1
  Exit Sub
H:
  If Err.Number = 28 Then Set O = Nothing
End Sub

Sub Main()
  Dim I As Long
  Dim P As Node

  Console.Show
  Set O = New Node
  Set P = O
  For I = 2 To 300000
    Set P.NextNode = New Node
    Set P = P.NextNode
  Next I
  Set P = Nothing
  R 1
  Console.WriteLine "back " & Count
  Set P = New Node
  Set P = Nothing
  Console.WriteLine "end " & Count
End Sub
