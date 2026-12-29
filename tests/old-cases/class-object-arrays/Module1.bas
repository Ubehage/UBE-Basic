Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Private Kept(1 To 2) As Class1
Private Held() As Class1

Private Function Make(ByVal Name As String) As Class1
  Dim X As Class1
  Set X = New Class1
  X.Name = Name
  Set Make = X
End Function

Private Sub Clear(X As Class1)
  Set X = Nothing
End Sub

Private Sub Show(ByVal X As Class1)
  If (X Is Nothing) Then
    Console.WriteLine "  Nothing"
  Else
    Console.WriteLine "  " & X.Name
  End If
End Sub

Private Sub Fill(A() As Class1)
  Dim I As Long
  For I = LBound(A) To UBound(A)
    Set A(I) = Make("f" & I)
  Next I
End Sub

Private Function Index(ByVal N As Long) As Long
  Console.WriteLine "  index " & N
  Index = N
End Function

Private Sub Locals()
  Dim A As Class1
  Dim B(1 To 2) As Class1
  Dim C As Class1
  Dim D() As Class1
  Set A = Make("la")
  Set B(1) = Make("lb1")
  Set B(2) = Make("lb2")
  Set C = Make("lc")
  ReDim D(0 To 1)
  Set D(1) = Make("ld1")
  Set D(0) = Make("ld0")
  Console.WriteLine "locals end"
End Sub

Sub Main()
  Console.Show
  Dim A(1 To 3) As Class1
  Dim D() As Class1
  Dim E() As Class1
  Dim I As Long
  Console.WriteLine "== fixed"
  Set A(1) = Make("a1")
  Set A(2) = Make("a2")
  Set A(3) = A(1)
  Console.WriteLine (A(1) Is A(3)) & " " & (A(1) Is A(2)) & " " & (A(2) Is Nothing)
  Console.WriteLine A(2).Name & " " & A(2).Size
  A(2).Name = "a2x"
  Show A(2)
  Console.WriteLine "== replace"
  Set A(2) = Make("a2new")
  Console.WriteLine "== nothing"
  Set A(1) = Nothing
  Console.WriteLine "  a1 still in A(3)"
  Set A(3) = Nothing
  Console.WriteLine "== byref"
  Clear A(2)
  Show A(2)
  Console.WriteLine "== order of index and value"
  Set A(Index(1)) = Make("ord")
  Console.WriteLine "== erase fixed"
  Set A(2) = Make("e2")
  Set A(3) = Make("e3")
  Erase A
  Show A(1)
  Console.WriteLine "== dynamic"
  ReDim D(1 To 3)
  For I = 1 To 3
    Set D(I) = Make("d" & I)
  Next I
  Console.WriteLine "== preserve smaller"
  ReDim Preserve D(1 To 1)
  Show D(1)
  Console.WriteLine "== preserve larger"
  ReDim Preserve D(1 To 2)
  Show D(1)
  Show D(2)
  Console.WriteLine "== redim"
  ReDim D(1 To 2)
  Show D(1)
  Console.WriteLine "== fill"
  Fill D
  Console.WriteLine "== copy"
  E = D
  Console.WriteLine (E(1) Is D(1)) & " " & (E(2) Is D(2))
  Erase D
  Console.WriteLine "== erase copy"
  Erase E
  Console.WriteLine "== errors"
  On Error Resume Next
  I = 9
  Show A(I)
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Console.WriteLine A(1).Name
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Set D(1) = Make("nothere")
  Console.WriteLine "  " & Err.Number
  Err.Clear
  Set A(I) = Make("outside")
  Console.WriteLine "  " & Err.Number
  Err.Clear
  On Error GoTo 0
  Console.WriteLine "== temporary"
  Set A(1) = Make("t").Self
  Console.WriteLine "  " & A(1).Name
  Console.WriteLine "== field of element"
  Set A(2) = Make("m")
  Set A(2).Other = Make("mo")
  Set A(3) = A(2).Other
  Show A(3)
  Console.WriteLine "== locals"
  Locals
  Console.WriteLine "== module"
  Set Kept(2) = Make("k2")
  Set Kept(1) = Make("k1")
  ReDim Held(0 To 1)
  Set Held(1) = Make("h1")
  Set Held(0) = Make("h0")
  Console.WriteLine "main end"
End Sub
