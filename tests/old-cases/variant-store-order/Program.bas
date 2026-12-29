'The order of a store into a Variant: the value, or the target's indexes, first (VB6, measured 2026-12-18).
Option Explicit
Type TV
  VA(3) As Variant
  L As Long
End Type
Dim Calls As String
Function Bump(ByVal N As Long) As Long
  Calls = Calls & "v" & N
  Bump = N
End Function
Function GetH(ByVal N As Long) As Holder
  Calls = Calls & "h" & N
  Set GetH = New Holder
End Function
Sub Show(ByVal Name As String)
  Console.WriteLine Name & " " & Calls
  Calls = ""
End Sub
Sub TryOut()
  Dim VA(3) As Variant
  On Error Resume Next
  VA(Bump(9)) = Bump(2)
  Calls = Calls & "e" & Err.Number
End Sub
Sub Main()
  Dim VA(3) As Variant
  Dim V2(3, 3) As Variant
  Dim R As TV
  Dim VH As Variant
  Dim H As New Holder
  Dim S As String
  Dim HA(1) As Holder
  Console.Show
  VA(Bump(1)) = Bump(2)
  Show "a"
  V2(Bump(1), Bump(2)) = Bump(3)
  Show "b"
  R.VA(Bump(1)) = Bump(2)
  Show "c"
  VH = Array(1, 2, 3)
  VH(Bump(1)) = Bump(2)
  Show "d"
  H.VA = Array(1, 2, 3)
  H.VA(Bump(1)) = Bump(2)
  Show "e"
  VA(Bump(1)) = "x" & Bump(2)
  Show "f"
  TryOut
  Show "g"
  S = "abc"
  VA(Bump(1)) = S
  Show "h"
  Set VA(Bump(1)) = GetH(2)
  Show "i"
  Set HA(0) = New Holder
  Set HA(1) = New Holder
  HA(Bump(1)).V = Bump(2)
  Show "j"
  VA(Bump(1)) = GetH(2).V
  Show "k"
End Sub
