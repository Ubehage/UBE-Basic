Attribute VB_Name = "Module1"
Option Explicit

Public Type TA
  B As Byte
  L As Long
End Type
Public Type TS
  B As Byte
  S As String
  L As Long
End Type
Public Type TD
  B As Byte
  V() As Long
End Type
Public Type TJ
  B As Byte
  O As Object
End Type
Public Type TV
  B As Byte
  V As Variant
End Type
Public Type TP
  B As Byte
  P As LongPtr
End Type
Public Type TN
  A As TS
  B As Byte
  D As Double
End Type
Public Type TR
  A(2) As TA
  B As Byte
End Type

'Len of a record is its size as laid out, the same as LenB (owner, 2026-12-20).
Sub Main()
  Dim A As TA, S As TS, D As TD, O As TJ, V As TV, P As TP, N As TN, R As TR
  Dim AR(3) As TS, DR() As TN, C As New Class1
  Console.Show
  Console.WriteLine "TA " & Len(A) & " " & LenB(A)
  Console.WriteLine "TS " & Len(S) & " " & LenB(S)
  Console.WriteLine "TD " & Len(D) & " " & LenB(D)
  Console.WriteLine "TJ " & Len(O) & " " & LenB(O)
  Console.WriteLine "TV " & Len(V) & " " & LenB(V)
  Console.WriteLine "TP " & Len(P) & " " & LenB(P)
  Console.WriteLine "TN " & Len(N) & " " & LenB(N)
  Console.WriteLine "TR " & Len(R) & " " & LenB(R)
  Console.WriteLine "member N.A " & Len(N.A) & " " & LenB(N.A)
  Console.WriteLine "member R.A(1) " & Len(R.A(1)) & " " & LenB(R.A(1))
  Console.WriteLine "element AR(1) " & Len(AR(1)) & " " & LenB(AR(1))
  ReDim DR(2)
  Console.WriteLine "element DR(0) " & Len(DR(0)) & " " & LenB(DR(0))
  Console.WriteLine "parameter " & Sizes(N)
  Console.WriteLine "field " & C.Sizes()
  Console.WriteLine "function " & Len(MakeS()) & " " & LenB(MakeS())
End Sub

'Len and LenB of a record parameter.
Function Sizes(X As TN) As String
  Sizes = Len(X) & " " & LenB(X)
End Function

'A record a Function gives (Len does not call it).
Function MakeS() As TS
  MakeS.L = 1
End Function
