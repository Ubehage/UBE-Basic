Attribute VB_Name = "Module1"
'CStr of Doubles and Singles, and Round, over many values: random bit patterns of every exponent, decimals,
'exact halves (the 16th digit a 5 and nothing after it), powers of ten and their neighbours, and the numbers
'next to 10^15. Each set prints a checksum of the texts. Then a speed part: CStr of 1/3, 1.5E+300 and 1.5E-300.
Option Explicit

Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Sub RtlMoveMemory Lib "kernel32" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)

Private Seed As LongLong
Private Sum As LongLong
Private Count As Long

Private Function NextRandom() As LongLong
  Seed = ((Seed * 48271) Mod 2147483647)
  NextRandom = Seed
End Function

Private Function FromBits(ByVal Bits As LongLong) As Double
  Dim Value As Double

  Call RtlMoveMemory(VarPtr(Value), VarPtr(Bits), 8)
  FromBits = Value
End Function

Private Function ToBits(ByVal Value As Double) As LongLong
  Dim Bits As LongLong

  Call RtlMoveMemory(VarPtr(Bits), VarPtr(Value), 8)
  ToBits = Bits
End Function

'Adds a text to the checksum.
Private Sub Add(ByVal Text As String)
  Dim Index As Long

  For Index = 1 To Len(Text)
    Sum = (((Sum * 31) + AscW(Mid$(Text, Index, 1))) Mod 1000000007)
  Next Index
  Sum = (((Sum * 31) + 7) Mod 1000000007)
  Count = (Count + 1)
End Sub

'Adds CStr of the value, of it as a Single and of it rounded, where those fit.
Private Sub Check(ByVal Value As Double)
  Dim Small As Single

  Add CStr(Value)
  If ((Value < 1E+30) And (Value > -1E+30)) Then
    If ((Value > 1E-30) Or (Value < -1E-30)) Then
      Small = Value
      Add CStr(Small)
    End If
    If ((Value < 1E+15) And (Value > -1E+15)) Then Add CStr(Round(Value, (1 + (Count Mod 12))))
  End If
End Sub

Private Sub Report(ByVal Name As String)
  Console.WriteLine Name & ": " & CStr(Count) & " texts, checksum " & CStr(Sum)
  Sum = 0
  Count = 0
End Sub

Sub Main()
  Dim Index As Long
  Dim Bits As LongLong
  Dim Whole As LongLong
  Dim Power As Long
  Dim Value As Double
  Dim Nth As Long
  Dim Limit(0 To 15) As LongLong
  Dim Ticks As Long
  Dim Values(0 To 2) As Double
  Dim Total As Long

  Console.Show
  Console.WriteLine CStr(1# / 3#) & " " & CStr(1.5E+300) & " " & CStr(1.5E-300) & " " & CStr(4.94065645841247E-324) & " " & CStr(0.1) & " " & CStr(CSng(0.1))
  Limit(0) = 10
  For Nth = 1 To 15
    Limit(Nth) = (Limit(Nth - 1) * 10)
  Next Nth
  Seed = 12345
  For Index = 1 To 100000
    Bits = ((NextRandom() * 4294967296) Xor ((NextRandom() * 2) + (Index And 1)))
    If (((Bits \ 4503599627370496) And 2047) <> 2047) Then Check FromBits(Bits)
  Next Index
  Report "bit patterns"
  For Index = 1 To 100000
    Whole = ((NextRandom() * 4194304) + (NextRandom() Mod 4194304))
    Whole = (Whole Mod Limit(Index Mod 16))
    Power = CLng(NextRandom() Mod 40)
    If ((Index Mod 2) = 0) Then Value = (Whole / (10# ^ Power)) Else Value = (Whole * (10# ^ Power))
    Check Value
    Check -Value
  Next Index
  Report "decimals"
  For Index = 1 To 10000
    Whole = (1000000000000000 + ((NextRandom() * 3000017) Mod 8000000000000000))
    Whole = (((Whole \ 10) * 10) + 5)
    If (Whole < 9007199254740992) Then
      Value = Whole
      For Nth = 0 To 12
        Check Value
        Value = (Value / 2#)
      Next Nth
    End If
  Next Index
  Report "halves"
  For Power = -323 To 308
    Bits = ToBits(CDbl("1E" & CStr(Power)))
    For Nth = -3 To 3
      Check FromBits((Bits + Nth))
    Next Nth
  Next Power
  Report "powers of ten"
  Value = 999999999999999#
  For Index = 1 To 2000
    Check Value
    Value = FromBits((ToBits(Value) + 1))
  Next Index
  Report "next to 10^15"
  Values(0) = (1# / 3#)
  Values(1) = 1.5E+300
  Values(2) = 1.5E-300
  Ticks = GetTickCount()
  For Index = 1 To 300000
    Total = (Total + Len(CStr(Values(Index Mod 3))))
  Next Index
  Ticks = (GetTickCount() - Ticks)
  If (Ticks < 300) Then
    Console.WriteLine "fast: " & CStr(Total)
  Else
    Console.WriteLine "slow: " & CStr(Total) & " in " & CStr(Ticks) & " ms"
  End If
End Sub
