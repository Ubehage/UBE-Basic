Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long

Private Type Pair
  First As Class1
  Text As String
  Second As Class1
End Type

Private Type Outer
  Inner As Pair
  Last As Class1
End Type

Private Kept As Pair
Private Many() As Pair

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

Private Function Index(ByVal N As Long) As Long
  Console.WriteLine "  index " & N
  Index = N
End Function

Private Sub SetFirst(P As Pair, ByVal Name As String)
  Set P.First = Make(Name)
End Sub

Private Function MakePair(ByVal Name As String) As Pair
  Set MakePair.First = Make(Name & "1")
  Set MakePair.Second = Make(Name & "2")
  MakePair.Text = Name
End Function

Private Sub Temps()
  Dim I As Long
  For I = 1 To 3
    Console.WriteLine "  " & MakePair("t" & I).First.Name
  Next I
  Console.WriteLine "  " & MakePair("u").First.Name & MakePair("v").Second.Name
  Console.WriteLine "temps end"
End Sub

Private Sub Locals()
  Dim O As Outer
  Dim A As Pair
  Dim B(1 To 2) As Pair
  Set A.Second = Make("la2")
  Set A.First = Make("la1")
  Set O.Last = Make("lol")
  Set O.Inner.First = Make("loi1")
  Set B(2).First = Make("lb21")
  Set B(1).Second = Make("lb12")
  Console.WriteLine "locals end"
End Sub

Sub Main()
  Console.Show
  Dim O As Outer
  Dim A As Pair
  Dim B As Pair
  Dim R(1 To 3) As Pair
  Dim I As Long
  Console.WriteLine "== member"
  Show A.First
  Set A.First = Make("a1")
  Console.WriteLine "  " & A.First.Name & " " & A.First.Size
  A.First.Name = "a1x"
  Show A.First
  Console.WriteLine (A.First Is Nothing) & " " & (A.Second Is Nothing)
  Console.WriteLine "== replace"
  Set A.First = Make("a1new")
  Console.WriteLine "== copy"
  Set A.Second = Make("a2")
  B = A
  Console.WriteLine (B.First Is A.First) & " " & (B.Second Is A.Second)
  Set A.First = Nothing
  Console.WriteLine "  first still in B"
  Show B.First
  Console.WriteLine "== copy over"
  Set A.First = Make("c1")
  Set A.Second = Make("c2")
  Set B.First = Make("b1")
  B = A
  Console.WriteLine "  copied"
  Set A.First = Nothing
  Set A.Second = Nothing
  Set B.First = Nothing
  Set B.Second = Nothing
  Console.WriteLine "== byref"
  SetFirst A, "p1"
  Show A.First
  SetFirst A, "p2"
  Console.WriteLine "== function"
  B = MakePair("f")
  Console.WriteLine "  " & B.Text & " " & B.First.Name & " " & B.Second.Name
  Console.WriteLine "  " & MakePair("g").Second.Name
  Temps
  Console.WriteLine "== nested"
  Set O.Inner.Second = Make("oi2")
  Set O.Last = Make("ol")
  Set O.Inner.First = O.Last
  Console.WriteLine (O.Inner.First Is O.Last)
  O.Inner = A
  Console.WriteLine "  inner replaced"
  Show O.Inner.First
  Console.WriteLine "== array"
  For I = 1 To 3
    Set R(I).First = Make("r" & I & "1")
    Set R(I).Second = Make("r" & I & "2")
  Next I
  R(2).First.Name = "r21x"
  Show R(2).First
  Set R(Index(3)).Second = Make("ord")
  Console.WriteLine "== erase"
  Erase R
  Show R(1).First
  Console.WriteLine "== dynamic"
  ReDim Many(1 To 3)
  For I = 1 To 3
    Set Many(I).Second = Make("m" & I)
  Next I
  ReDim Preserve Many(1 To 1)
  Console.WriteLine "  shrunk"
  ReDim Many(1 To 2)
  Console.WriteLine "  redone"
  Console.WriteLine "== errors"
  On Error Resume Next
  I = 9
  Set R(I).First = Make("outside")
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Console.WriteLine R(1).First.Name
  Console.WriteLine "  " & Err.Number
  Err.Clear
  R(1).Second.Name = "x"
  Console.WriteLine "  " & Err.Number
  Err.Clear
  On Error GoTo 0
  Console.WriteLine "== locals"
  Locals
  Console.WriteLine "== module"
  Set Kept.Second = Make("k2")
  Set Kept.First = Make("k1")
  Set Many(2).First = Make("mm")
  Console.WriteLine "main end"
End Sub
