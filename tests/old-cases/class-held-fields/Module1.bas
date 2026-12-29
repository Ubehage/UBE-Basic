Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Private A(1 To 2) As Class1

Private Function Make(ByVal Name As String) As Class1
  Dim X As Class1
  Set X = New Class1
  X.Name = Name
  Set Make = X
End Function

Private Sub Show(ByVal X As Class1)
  If (X Is Nothing) Then
    Console.WriteLine "  Nothing"
  Else
    Console.WriteLine "  " & X.Name
  End If
End Sub

Private Function Drop() As String
  Console.WriteLine "  dropping"
  Set A(1) = Nothing
  Drop = "dropped"
End Function

Private Function MakeDrop() As Class1
  Console.WriteLine "  dropping"
  Set A(1) = Nothing
  Set MakeDrop = Make("md")
End Function

Private Sub Change(S As String)
  S = "changed"
End Sub

Private Sub Clear(X As Class1)
  Set X = Nothing
End Sub

Sub Main()
  Console.Show
  Console.WriteLine "== call field"
  Console.WriteLine Make("e").Name & " " & Make("f").Size
  Console.WriteLine "== element field"
  Set A(1) = Make("a")
  A(1).Name = "a2"
  Console.WriteLine "  " & A(1).Name & " " & Len(A(1).Name)
  Console.WriteLine "== field byref"
  Change A(1).Name
  Console.WriteLine "  " & A(1).Name
  Set A(1).Other = Make("o")
  Clear A(1).Other
  Show A(1).Other
  On Error Resume Next
  Console.WriteLine "== nothing element"
  A(2).Name = Make("n").Name
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Set A(2).Other = Make("z")
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Console.WriteLine "  " & A(2).Name
  Console.WriteLine "  " & Err.Number
  Err.Clear
  On Error GoTo 0
  Console.WriteLine "== erase"
  Erase A
  Console.WriteLine "main end"
End Sub
