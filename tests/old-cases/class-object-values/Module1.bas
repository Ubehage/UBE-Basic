Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long

Private Function Make(ByVal Name As String) As Class1
  Dim X As Class1
  Set X = New Class1
  X.Name = Name
  Set Make = X
End Function

Private Function MakeNothing() As Class1
End Function

Private Sub Show(ByVal X As Class1)
  If X Is Nothing Then
    Console.WriteLine "show: Nothing"
  Else
    Console.WriteLine "show: " & X.Name
  End If
End Sub

Private Sub Swap(A As Class1, B As Class1)
  Dim T As Class1
  Set T = A
  Set A = B
  Set B = T
End Sub

Private Sub Rename(X As Class1)
  X.Name = X.Name & "!"
  Set X = Nothing
End Sub

Sub Main()
  Console.Show
  Dim X As Class1
  Dim Y As Class1
  Dim N As Long
  Console.WriteLine "== function"
  Set X = Make("a")
  Console.WriteLine "made " & X.Name & " size " & X.Size
  Console.WriteLine "== byval"
  Show X
  Show Nothing
  Show Make("b")
  Console.WriteLine "after show b"
  Console.WriteLine "== byref"
  Set Y = Make("c")
  Swap X, Y
  Console.WriteLine "x " & X.Name & " y " & Y.Name
  Set X.Other = Make("d")
  Rename X.Other
  Console.WriteLine "field kept: " & (X.Other Is Nothing)
  Show X.Other
  Console.WriteLine "== temporary in a condition"
  If Make("e").Size = 1 Then Console.WriteLine "size one"
  Console.WriteLine "after if"
  Console.WriteLine "== is"
  Console.WriteLine (X.Self Is X) & " " & X.IsMe(X) & " " & X.IsMe(Y) & " " & (MakeNothing Is Nothing)
  Console.WriteLine "== discarded"
  Make "f"
  Console.WriteLine "after discarded"
  Console.WriteLine "== pair"
  Set Y = X.Pair()
  Console.WriteLine "pair " & Y.Name & " of " & (Y.Other Is X)
  Console.WriteLine "== error 91 through a temporary"
  On Error Resume Next
  N = MakeNothing().Size
  Console.WriteLine "err " & Err.Number
  Err.Clear
  On Error GoTo 0
  Console.WriteLine "== end"
  Set X = Nothing
  Console.WriteLine "x cleared"
  Set Y = Nothing
  Console.WriteLine "end of Main"
End Sub
