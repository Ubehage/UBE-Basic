Attribute VB_Name = "Program"
' Property Let and Set with Optional parameters before the value: left out at the end or between commas they get
' their defaults, also by name (P(J:=3) = 5); the Property Get may be Optional where the Let is not and the other
' way round, with other defaults (VB6); in a module, a class (Class1.cls), early and late. UBE 0.0.288 refused them
' ("must be Optional too").
Option Explicit
Private M(1 To 3) As Long
Private Last As String

Property Get P(Optional I As Long = 2) As Long
  P = M(I)
End Property

Property Let P(Optional I As Long = 1, ByVal NewV As Long)
  M(I) = NewV
End Property

Property Let Q(Optional A As Variant, Optional B As Variant = "b", ByVal NewV As String)
  Last = IsMissing(A) & " " & VarType(A) & " " & B & " " & NewV
End Property

Property Let Two(Optional I As Long = 1, Optional J As Long = 2, ByVal NewV As Long)
  Last = I & " " & J & " " & NewV
End Property

Property Let Req(I As Long, ByVal NewV As Long)
  Last = "Req " & I & " " & NewV
End Property

Property Get Plain(I As Long) As Long
  Plain = M(I) * 100
End Property

Property Let Plain(Optional I As Long = 3, ByVal NewV As Long)
  M(I) = NewV
End Property

Sub Main()
  Dim C As New Class1
  Dim O As Object
  Console.Show
  P = 5
  P(2) = 7
  Console.WriteLine P & " " & P(1) & " " & M(1) & " " & M(2)
  Q = "x"
  Console.WriteLine Last
  Q(1) = "y"
  Console.WriteLine Last
  Q(, "z") = "w"
  Console.WriteLine Last
  Q(B:="n") = "v"
  Console.WriteLine Last
  Two = 9
  Console.WriteLine Last
  Two(J:=3) = 8
  Console.WriteLine Last
  Two(J:=4, I:=5) = 7
  Console.WriteLine Last
  Two(6, J:=7) = 6
  Console.WriteLine Last
  Two(, 8) = 5
  Console.WriteLine Last
  Req(I:=2) = 5
  Console.WriteLine Last
  Plain = 4
  Console.WriteLine M(3) & " " & Plain(3)
  Set C.R = C
  Console.WriteLine C.Info
  Set C.R(3) = Nothing
  Console.WriteLine C.Info
  C.R = "text"
  Console.WriteLine C.Info
  Set O = C
  O.R(4) = 0
  Console.WriteLine C.Info
  O.R = 1
  Console.WriteLine C.Info
  Set O.R = C
  Console.WriteLine C.Info
  Set O.R(5) = Nothing
  Console.WriteLine C.Info
  C.V = 9
  Console.WriteLine C.V & " " & C.V(2) & " " & C.V(1)
  O.V(1) = 8
  Console.WriteLine C.V & " " & C.V(1) & " " & O.V & " " & O.V(1)
  O.V = 6
  Console.WriteLine C.V(2)
End Sub
