Option Explicit

Private Type TP
  X As Long
  Y As Long
End Type

Private Type TIn
  B() As Byte
End Type

Private Type TOut
  Head As Integer
  I(1) As TIn
  P() As TP
End Type

Private Type TL
  L() As Long
End Type

Private Declare Function CallWindowProcW Lib "user32" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, Record As TOut) As LongPtr
Private Declare Function CallAny Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, Record As Any) As LongPtr
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Dest As Any, Src As Any, ByVal Length As LongPtr)
Private Declare Function SafeArrayDestroy Lib "oleaut32" (ByVal P As LongPtr) As Long
Private Declare Function SafeArrayCreate Lib "oleaut32" (ByVal VT As Integer, ByVal Dims As Long, Bounds As Long) As LongPtr

Private Seen As String

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Dim P As LongPtr, B(3) As Long, NP As LongPtr
  Select Case Message
    Case 1
      P = PeekLongPtr(LParam + 16)
      Seen = "inner " & PeekByte(PeekLongPtr(P + 16) + 2) & " " & Hex$(SafeArrayDestroy(P))
      P = PeekLongPtr(LParam + 24)
      Seen = Seen & " points " & PeekLong(PeekLongPtr(P + 16) + 12) & " " & Hex$(SafeArrayDestroy(P)) & " " & PeekLong(P + 4)
      PokeByte PeekLongPtr(PeekLongPtr(LParam + 8) + 16), 77
    Case 2
      B(0) = 2: B(1) = 3: B(2) = 2: B(3) = 1
      NP = SafeArrayCreate(17, 2, B(0))
      PokeByte PeekLongPtr(NP + 16) + 1, 55
      PokeLongLong (LParam + 16), NP
    Case 3
      B(0) = 2: B(1) = 4
      NP = SafeArrayCreate(3, 1, B(0))
      PokeLong PeekLongPtr(NP + 16) + 4, 44
      PokeLongLong LParam, NP
  End Select
End Function

Sub Main()
  Dim R As TOut, L As TL, M As TL
  Console.Show
  ReDim R.I(0).B(5)
  ReDim R.I(1).B(1 To 3)
  R.I(1).B(3) = 9
  ReDim R.P(-1 To 1)
  R.P(0).Y = 12
  Call CallWindowProcW(AddressOf Proc, 0, 1, 0, R)
  Console.WriteLine Seen
  Console.WriteLine "after " & R.I(0).B(0) & " " & UBound(R.I(1).B) & " " & R.P(0).Y
  Call CallWindowProcW(AddressOf Proc, 0, 2, 0, R)
  Console.WriteLine "taken " & LBound(R.I(1).B, 1) & " " & UBound(R.I(1).B, 1) & " " & LBound(R.I(1).B, 2) & " " & UBound(R.I(1).B, 2) & " " & R.I(1).B(4, 1)
  R.I(1).B(4, 1) = 66
  ReDim Preserve R.I(1).B(3 To 4, 1 To 2)
  Console.WriteLine "own " & R.I(1).B(4, 1) & " " & UBound(R.I(0).B)
  Call CallAny(AddressOf Proc, 0, 3, 0, L)
  Console.WriteLine "as any " & LBound(L.L) & " " & UBound(L.L) & " " & L.L(5)
  ReDim M.L(2)
  M.L(2) = 22
  CopyMemory L, M, 8
  L.L(2) = 23
  Console.WriteLine "copied " & UBound(L.L) & " " & L.L(2) & " " & M.L(2)
End Sub
