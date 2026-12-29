Option Explicit

Private Type Held
  N As Long
  V As Variant
  S As String
  F(1) As Variant
  A() As Variant
End Type

Private Type Row
  Name As String
  V As Variant
End Type

Private Type Rows
  R() As Row
End Type

Private Declare Function CallH Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, Record As Held) As LongPtr
Private Declare Function CallR Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, Record As Rows) As LongPtr
Private Declare Function SafeArrayAllocDescriptor Lib "oleaut32" (ByVal Dims As Long, Result As LongPtr) As Long
Private Declare Function SafeArrayAllocData Lib "oleaut32" (ByVal P As LongPtr) As Long
Private Declare Function SysAllocString Lib "oleaut32" (ByVal P As LongPtr) As LongPtr
Private Declare Function SafeArrayCreate Lib "oleaut32" (ByVal VT As Integer, ByVal Dims As Long, Bounds As Long) As LongPtr
Private Declare Function SafeArrayRedim Lib "oleaut32" (ByVal P As LongPtr, Bound As Long) As Long

Private Seen As String
Private T As String
Private OffV As LongPtr, OffS As LongPtr, OffF As LongPtr, OffA As LongPtr

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Dim P As LongPtr, B(1) As Long
  Dim D As LongPtr
  P = PeekLongPtr(LParam + OffA)
  Select Case Message
    Case 1
      B(0) = 9: B(1) = 0
      Seen = "seen " & PeekInteger(LParam + OffV) & " " & PeekLong(LParam + OffV + 8) & " " & PeekInteger(LParam + OffF + 24) & " " & PeekInteger(P) & " " & PeekLong(P + 4) & " " & Hex$(SafeArrayRedim(P, B(0)))
      PokeLong LParam + OffV + 8, 77
      PokeLongLong LParam + OffS, StrPtr(T)
    Case 2
      B(0) = 2: B(1) = 0
      PokeLongLong LParam + OffA, SafeArrayCreate(12, 1, B(0))
    Case 3
      PokeLongLong LParam + OffA, 0
    Case 4
      Call SafeArrayAllocDescriptor(1, P)
      PokeLong P + 4, 32
      PokeLong P + 24, 1
      PokeLong P + 28, 0
      Call SafeArrayAllocData(P)
      D = PeekLongPtr(P + 16)
      PokeLongLong D, SysAllocString(StrPtr(T))
      PokeInteger D + 8, 8
      PokeLongLong D + 16, SysAllocString(StrPtr(T))
      PokeLongLong D + 24, 12345
      PokeLongLong LParam, P
  End Select
End Function

Sub Main()
  Dim R As Held
  Console.Show
  OffV = VarPtr(R.V) - VarPtr(R): OffS = VarPtr(R.S) - VarPtr(R)
  OffF = VarPtr(R.F(0)) - VarPtr(R): OffA = VarPtr(R.F(1)) + 24 - VarPtr(R)
  T = "other"
  R.N = 1: R.V = 5&: R.S = "abc"
  R.F(0) = "text": R.F(1) = 2.5
  ReDim R.A(3)
  R.A(0) = "zero": R.A(3) = 3
  Call CallH(AddressOf Proc, 0, 1, 0, R)
  Console.WriteLine Seen
  Console.WriteLine "after " & R.V & " " & VarType(R.V) & " " & R.S & " " & (StrPtr(R.S) <> StrPtr(T)) & " " & R.F(0) & " " & R.F(1) & " " & R.A(0) & " " & R.A(3)
  ReDim Preserve R.A(4)
  R.A(4) = "four"
  On Error Resume Next
  Call CallH(AddressOf Proc, 0, 2, 0, R)
  Console.WriteLine "replaced " & Err.Number & " " & UBound(R.A) & " " & R.A(0) & " " & R.A(4)
  Err.Clear
  Call CallH(AddressOf Proc, 0, 3, 0, R)
  Console.WriteLine "emptied " & Err.Number & " " & UBound(R.A) & " " & R.A(4)
  Err.Clear
  On Error GoTo 0
  Dim W As Rows
  ReDim W.R(1)
  W.R(0).V = "kept"
  Call CallR(AddressOf Proc, 0, 4, 0, W)
  Console.WriteLine "rows " & UBound(W.R) & " " & W.R(0).Name & " " & VarType(W.R(0).V)
  W.R(0).V = "own"
  Console.WriteLine "own " & W.R(0).V
End Sub
