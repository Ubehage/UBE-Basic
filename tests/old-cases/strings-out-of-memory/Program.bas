Option Explicit

'With the memory full, the String functions whose error 7 (Out of memory) the library lost before 0.0.222 fail
'the statement and leave S as it was (T38). Main gives 100000, plus a bit for each check that does not fail as
'it should: 1 Chr$, 2 ChrA$, 4 UCase$, 8 LCase$, 16 Trim$, 32 LTrim$, 64 RTrim$, 128 Hex$, 256 Oct$, 512 Hex$
'of a Long128, 1024 Oct$ of a Long128, 2048 the text of a Long128, 4096 Error$, 8192 Err.Description, 16384
'Split (which must leave A as it was), 32768 the text of a Double, 65536 of a Single, 131072 of a Boolean,
'262144 Str of a Long, 524288 of a Long128, 1048576 of a Double, 2097152 of a Single, 4194304 of a Currency,
'8388608 of a Boolean, 16777216 StrConv; of a number with 60 digits (read as a big number): 33554432 CDbl,
'67108864 Val, 134217728 IsNumeric, 268435456 CSng (each must leave its variable as it was).

Private Parts(0 To 99999) As String
Private S As String
Private Count As Long

'Fills the memory with Strings, halving their size until not even one character fits (again before each
'check: what a failed one gave back would let the next succeed).
Private Sub FillMemory()
  'Each String that does not fit fails its statement (error 7), which this loop reads to go on smaller.
  On Error Resume Next
  Dim Size As Long

  Size = 1048576
  Do While ((Size > 0) And (Count < 99999))
    Parts(Count) = String$(Size, "a")
    If (Err.Number = 0) Then
      Count = (Count + 1)
    Else
      Err.Clear
      Size = (Size \ 2)
    End If
  Loop
End Sub

'True when the statement before failed with error 7 and left S as it was; clears Err.
Private Function Failed() As Boolean
  Failed = ((Err.Number = 7) And (S = "kept"))
  Err.Clear
End Function

Function Main() As Long
  On Error Resume Next
  Dim Bad As Long
  Dim T As String
  Dim L As Long
  Dim B As Long128
  Dim A() As String
  Dim F As Double
  Dim G As Single
  Dim C As Currency
  Dim Y As Boolean
  Dim N As String
  Dim H As Single

  T = "  Mixed Text  "
  L = 255
  B = 12345
  F = 1.5
  G = 2.5
  C = 3.25
  Y = True
  N = String$(30, "7") & String$(30, "3")
  H = 4.5
  A = Split("one two", " ")
  S = "kept"
  FillMemory
  S = Chr$(L \ 3)
  If Not Failed() Then Bad = (Bad Or 1)
  FillMemory
  S = ChrA$(L \ 3)
  If Not Failed() Then Bad = (Bad Or 2)
  FillMemory
  S = UCase$(T)
  If Not Failed() Then Bad = (Bad Or 4)
  FillMemory
  S = LCase$(T)
  If Not Failed() Then Bad = (Bad Or 8)
  FillMemory
  S = Trim$(T)
  If Not Failed() Then Bad = (Bad Or 16)
  FillMemory
  S = LTrim$(T)
  If Not Failed() Then Bad = (Bad Or 32)
  FillMemory
  S = RTrim$(T)
  If Not Failed() Then Bad = (Bad Or 64)
  FillMemory
  S = Hex$(L)
  If Not Failed() Then Bad = (Bad Or 128)
  FillMemory
  S = Oct$(L)
  If Not Failed() Then Bad = (Bad Or 256)
  FillMemory
  S = Hex$(B)
  If Not Failed() Then Bad = (Bad Or 512)
  FillMemory
  S = Oct$(B)
  If Not Failed() Then Bad = (Bad Or 1024)
  FillMemory
  S = CStr(B)
  If Not Failed() Then Bad = (Bad Or 2048)
  FillMemory
  S = Error$(L \ 51)
  If Not Failed() Then Bad = (Bad Or 4096)
  FillMemory
  Err.Number = 5
  S = Err.Description
  If Not Failed() Then Bad = (Bad Or 8192)
  FillMemory
  A = Split(T, " ")
  If ((Err.Number <> 7) Or (UBound(A) <> 1)) Then Bad = (Bad Or 16384)
  Err.Clear
  FillMemory
  S = CStr(F)
  If Not Failed() Then Bad = (Bad Or 32768)
  FillMemory
  S = CStr(G)
  If Not Failed() Then Bad = (Bad Or 65536)
  FillMemory
  S = CStr(Y)
  If Not Failed() Then Bad = (Bad Or 131072)
  FillMemory
  S = Str(L)
  If Not Failed() Then Bad = (Bad Or 262144)
  FillMemory
  S = Str(B)
  If Not Failed() Then Bad = (Bad Or 524288)
  FillMemory
  S = Str(F)
  If Not Failed() Then Bad = (Bad Or 1048576)
  FillMemory
  S = Str(G)
  If Not Failed() Then Bad = (Bad Or 2097152)
  FillMemory
  S = Str(C)
  If Not Failed() Then Bad = (Bad Or 4194304)
  FillMemory
  S = Str(Y)
  If Not Failed() Then Bad = (Bad Or 8388608)
  FillMemory
  S = StrConv(T, vbFromUnicode)
  If Not Failed() Then Bad = (Bad Or 16777216)
  FillMemory
  F = CDbl(N)
  If ((Err.Number <> 7) Or (F <> 1.5)) Then Bad = (Bad Or 33554432)
  Err.Clear
  FillMemory
  F = Val(N)
  If ((Err.Number <> 7) Or (F <> 1.5)) Then Bad = (Bad Or 67108864)
  Err.Clear
  Y = False
  FillMemory
  Y = IsNumeric(N)
  If ((Err.Number <> 7) Or Y) Then Bad = (Bad Or 134217728)
  Err.Clear
  FillMemory
  H = CSng(N)
  If ((Err.Number <> 7) Or (H <> 4.5)) Then Bad = (Bad Or 268435456)
  Err.Clear
  Main = (100000 + Bad)
End Function
