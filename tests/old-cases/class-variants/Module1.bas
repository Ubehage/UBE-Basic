Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long

Public Type Pair
  First As Class1
  Second As Class1
End Type

Public Type Box
  Value As Variant
  Text As String
End Type

Public Held(1 To 2) As Class1
Public Kept As Pair

Private Function Make(ByVal Name As String) As Class1
  Set Make = New Class1
  Make.Name = Name
End Function

Private Function MakeV(ByVal Name As String) As Variant
  Set MakeV = Make(Name)
End Function

Private Sub Show(ByVal X As Class1)
  If (X Is Nothing) Then Console.WriteLine "  Nothing" Else Console.WriteLine "  " & X.Name
End Sub

Private Sub ShowV(ByVal V As Variant)
  Console.WriteLine "  " & VarType(V) & " " & TypeName(V) & " " & IsObject(V)
End Sub

Private Sub ShowRef(V As Variant)
  Console.WriteLine "  " & VarType(V) & " " & TypeName(V) & " " & IsObject(V)
  Set V = Nothing
End Sub

Private Sub Report(ByVal Where As String)
  Console.WriteLine "  " & Where & " " & Err.Number
  Err.Clear
End Sub

Private Sub Locals()
  Dim V As Variant
  Dim W As Variant
  Dim A(1 To 2) As Variant
  Set W = Make("lw")
  Set V = Make("lv")
  Set A(2) = Make("la2")
  Console.WriteLine "locals end"
End Sub

Sub Main()
  Console.Show
  Dim V As Variant
  Dim W As Variant
  Dim X As Class1
  Dim Y As Class2
  Dim A(1 To 3) As Variant
  Dim D() As Variant
  Dim B As Box
  Dim C As Box
  Dim N As Long
  Console.WriteLine "== kinds"
  Console.WriteLine "  " & VarType(V) & " " & TypeName(V) & " " & IsObject(V) & " " & IsEmpty(V)
  Set V = Make("v1")
  Console.WriteLine "  " & VarType(V) & " " & TypeName(V) & " " & IsObject(V) & " " & IsEmpty(V) & " " & IsNull(V)
  Set V = Nothing
  Console.WriteLine "  " & VarType(V) & " " & TypeName(V) & " " & IsObject(V) & " " & IsEmpty(V) & " " & (V Is Nothing)
  Console.WriteLine "== set and is"
  Set X = Make("x1")
  Set V = X
  Console.WriteLine "  " & (V Is X) & " " & (X Is V) & " " & (V Is Nothing)
  Set W = V
  Console.WriteLine "  " & (W Is X)
  Set X = Nothing
  Set V = Nothing
  Console.WriteLine "  still in W"
  Set X = W
  Show X
  Set W = Nothing
  Set X = Nothing
  Console.WriteLine "== replaced by a number"
  Set V = Make("v2")
  V = 5
  Console.WriteLine "  " & VarType(V)
  Set V = Make("v3")
  V = Empty
  Console.WriteLine "  " & VarType(V)
  Console.WriteLine "== let copies"
  On Error Resume Next
  Set V = Make("v4")
  W = V
  Report "W = V"
  Console.WriteLine "  " & VarType(W) & " " & IsObject(W)
  W = Empty
  N = V
  Report "N = V"
  N = V + 1
  Report "V + 1"
  Console.WriteLine "  " & ("a" & V)
  Report "a & V"
  Console.WriteLine V
  Report "WriteLine V"
  Console.WriteLine "  " & (V = V)
  Report "V = V"
  Console.WriteLine "== set from a variant"
  Set Y = V
  Report "Set Y = V (Class1)"
  Console.WriteLine "  " & (Y Is Nothing)
  W = 5
  Set X = W
  Report "Set X = W (5)"
  W = Empty
  Set X = W
  Report "Set X = W (Empty)"
  Set W = Nothing
  Set X = W
  Report "Set X = W (Nothing)"
  Show X
  Set X = V
  Report "Set X = V"
  Show X
  Set X = Nothing
  On Error GoTo 0
  Console.WriteLine "== parameters"
  Show V
  ShowV V
  ShowV Make("p1")
  Set X = Make("p2")
  ShowV X
  Set W = X
  Set X = Nothing
  ShowRef W
  Console.WriteLine "  after byref " & VarType(W)
  On Error Resume Next
  W = 7
  Show W
  Report "Show W (7)"
  On Error GoTo 0
  Console.WriteLine "== function"
  Set W = MakeV("f1")
  Console.WriteLine "  " & TypeName(W)
  Console.WriteLine "  " & TypeName(MakeV("f2"))
  Console.WriteLine "  after temp"
  Set W = Nothing
  Console.WriteLine "== arrays"
  Set A(1) = Make("a1")
  Set A(2) = A(1)
  A(3) = "text"
  Console.WriteLine "  " & TypeName(A(1)) & " " & (A(1) Is A(2)) & " " & TypeName(A(3))
  Erase A
  Console.WriteLine "  erased " & VarType(A(1))
  ReDim D(1 To 3)
  Set D(1) = Make("d1")
  Set D(3) = Make("d3")
  ReDim Preserve D(1 To 2)
  Console.WriteLine "  shrunk"
  Erase D
  Console.WriteLine "== records"
  Set B.Value = Make("b1")
  B.Text = "t"
  C = B
  Console.WriteLine "  " & (C.Value Is B.Value)
  Set B.Value = Nothing
  Console.WriteLine "  still in C"
  C.Value = 1
  Console.WriteLine "== locals"
  Locals
  Console.WriteLine "main end"
End Sub
