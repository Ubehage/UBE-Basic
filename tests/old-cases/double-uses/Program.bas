Option Explicit
Type Holder
  Values(1 To 3) As Single
  Total As Double
End Type
Function Milli(ByVal D As Double) As Long
  On Error Resume Next
  Milli = D * 1000
End Function
Function Scaled(ByVal D As Double, Optional ByVal Factor As Double = 3, Optional ByVal Small As Single) As Double
  On Error Resume Next
  Scaled = (D * Factor) + Small
End Function
Function Truth(ByVal B As Boolean) As String
  On Error Resume Next
  If B Then Truth = "T" Else Truth = "F"
End Function
Sub AddHalf(ByRef V As Double)
  On Error Resume Next
  V = V + 0.5
End Sub
Function Counted() As Double
  On Error Resume Next
  Static Total As Double
  Total = Total + 0.25
  Counted = Total
End Function
Function Huge() As Double
  On Error Resume Next
  Huge = 1E+300
End Function
Sub RaiseHalf()
  Err.Raise 5.5
End Sub
Sub Main()
  On Error Resume Next
  Console.Show
  Dim D As Double, F As Single, L As Long, I As Integer, H As Holder, A(0 To 3) As Long, S As String
  Console.WriteLine "optional " & Milli(Scaled(1.5)) & " " & Milli(Scaled(1.5, 0.5)) & " " & Milli(Scaled(1, Small:=0.25)) & " " & Milli(Scaled(2, , 1))
  Console.WriteLine "boolean " & Truth(0.4) & Truth(0) & Truth(-0.001) & Truth(D)
  D = 1
  AddHalf D
  AddHalf (D)
  L = 2
  AddHalf (L)
  Console.WriteLine "byref " & Milli(D) & " " & L
  Call Counted
  Console.WriteLine "static " & Milli(Counted()) & " " & Milli(Counted)
  D = 0.5
  L = 0
  Do While D
    D = D - 0.25
    L = L + 1
  Loop
  Console.WriteLine "loop " & L & " " & Milli(D)
  D = 0.5
  Console.WriteLine "logic " & (Not D) & " " & (D And 3) & " " & (1.5 Or 0) & " " & (2.5 Xor 1)
  A(2) = 7
  D = 1.5
  Console.WriteLine "index " & A(D) & " " & A(2.5)
  S = "abcd"
  Console.WriteLine "strings " & Mid$(S, 1.5, 2.5) & " " & ChrW$(65.5) & " " & Left$(S, 0.4) & "|" & Hex$(254.5)
  H.Values(2) = 0.75
  H.Total = H.Values(2) * 4
  Console.WriteLine "record " & Milli(H.Values(2)) & " " & Milli(H.Total)
  L = 5
  F = 2.5
  L = L * F
  I = F + F
  Console.WriteLine "stores " & L & " " & I
  Err.Clear
  RaiseHalf
  Console.WriteLine "raise " & Err
  Err.Clear
  Err = 52.5
  Console.WriteLine "err " & Err
  For L = 1 To 2.5 Step 0.6
    I = L
  Next L
  Console.WriteLine "for " & L & " " & I
  Err.Clear
  Huge
  Call Huge
  Console.WriteLine "discard " & Err
End Sub
