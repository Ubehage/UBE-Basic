'Empty written out where a value of another type is wanted: VB6 reads it as 0, "" or False (measured
' 2026-12-18), as it reads an empty Variant.
Option Explicit
Private Type R
  L As Long
  S As String
End Type
Sub TakeLong(ByVal X As Long)
  Console.WriteLine "bylong " & X
End Sub
Sub TakeString(ByVal X As String)
  Console.WriteLine "bystring [" & X & "]"
End Sub
Function GiveLong() As Long
  GiveLong = Empty
End Function
Sub Main()
  Dim L As Long, I As Integer, B As Byte, Bo As Boolean, S As String, D As Double, Sg As Single
  Dim C As Currency, Dt As Date, LL As Long
  Dim A(2) As Long, Rec As R, SA(1) As String
  Console.Show
  L = 5: L = Empty: Console.WriteLine "long " & L & " " & Err.Number
  I = 5: I = Empty: Console.WriteLine "int " & I
  B = 5: B = Empty: Console.WriteLine "byte " & B
  Bo = True: Bo = Empty: Console.WriteLine "bool " & Bo
  S = "x": S = Empty: Console.WriteLine "string [" & S & "] " & Len(S)
  D = 5: D = Empty: Console.WriteLine "double " & D
  Sg = 5: Sg = Empty: Console.WriteLine "single " & Sg
  C = 5: C = Empty: Console.WriteLine "currency " & C
  Dt = Now: Dt = Empty: Console.WriteLine "date " & CDbl(Dt)
  A(1) = 5: A(1) = Empty: Console.WriteLine "element " & A(1)
  SA(1) = "x": SA(1) = Empty: Console.WriteLine "selement [" & SA(1) & "]"
  Rec.L = 5: Rec.L = Empty: Console.WriteLine "member " & Rec.L
  Rec.S = "x": Rec.S = Empty: Console.WriteLine "smember [" & Rec.S & "]"
  TakeLong Empty
  TakeString Empty
  Console.WriteLine "func " & GiveLong()
  L = 7
  L = Empty + 3: Console.WriteLine "plus " & L
  S = Empty & "a": Console.WriteLine "concat [" & S & "]"
  L = 9: L = (Empty): Console.WriteLine "paren " & L
  If Empty = 0 Then Console.WriteLine "eq0"
  If Empty = "" Then Console.WriteLine "eqstr"
  L = CLng(Empty): Console.WriteLine "clng " & L
  Console.WriteLine "len " & Len(Empty)
  Console.WriteLine "err " & Err.Number
End Sub
