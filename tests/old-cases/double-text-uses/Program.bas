Option Explicit
Type Holder
  S As String
  D As Double
  F As Single
End Type
Dim ModS As String
Function Half(ByVal D As Double) As String
  Half = D / 2
End Function
Function Twice(ByVal S As String) As String
  Twice = S & S
End Function
Function AsDouble(ByVal D As Double) As Double
  AsDouble = D
End Function
Function AsSingle(ByVal F As Single) As Single
  AsSingle = F
End Function
Sub Show(ByVal S As String)
  Console.WriteLine "[" & S & "]"
End Sub
Sub Main()
  Console.Show
  Dim D As Double
  Dim F As Single
  Dim L As Long
  Dim S As String
  Dim T(1 To 3) As String
  Dim U() As String
  Dim H As Holder
  Dim Ds(0 To 1) As Double
  D = 1.5
  F = 0.1
  L = 7
  Console.WriteLine "D is " & D
  Console.WriteLine D & " and " & F
  Console.WriteLine "x" & 1 / 3
  Console.WriteLine "x" & 1.5 * 2
  Console.WriteLine "x" & -D & "y" & L / 2 & "z" & F * 2
  Console.WriteLine CStr(2.5 * 2) & CStr(F) & CStr(D / 3)
  Console.WriteLine CStr(F + F) & " " & CStr(F + 0.1) & " " & CStr(F * 3)
  S = F
  Console.WriteLine S
  S = D * 1E+20
  Console.WriteLine S
  S = 1 / 7
  Console.WriteLine S
  ModS = -D / 1000000
  Console.WriteLine ModS
  T(2) = D
  Console.WriteLine T(2)
  ReDim U(0 To 1)
  U(1) = F / 3
  Console.WriteLine U(1)
  H.S = 2 / 3
  Console.WriteLine H.S
  H.D = "2"
  H.F = "-3"
  Console.WriteLine H.D & " " & H.F
  Ds(1) = "12"
  Console.WriteLine Ds(1) / 5
  Console.WriteLine Half(L)
  Console.WriteLine Half("5")
  Console.WriteLine Twice(F)
  Console.WriteLine AsDouble("4") / 8
  Console.WriteLine AsSingle("1") / 3
  Show D / 4
  Show 1E+16
  Show 123456789012345#
  Console.WriteLine D
  Console.WriteLine F
  Console.WriteLine 1#
  Console.WriteLine 0.000015
  Console.WriteLine 1E-15 * 1.5
  Console.WriteLine (D = 1.5) & " " & (F < D)
  Err.Description = D * 2
  Console.WriteLine Err.Description
  Console.WriteLine Len(CStr(D)) & " " & Len(D & "")
  Console.WriteLine Left$(D & "", 2) & Mid$(1 / 4 & "", 2)
End Sub
