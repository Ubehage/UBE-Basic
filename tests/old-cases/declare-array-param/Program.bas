Option Explicit

Private Declare Function CallL Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, A() As Long) As LongPtr
Private Declare Function CallS Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, A() As String) As LongPtr
Private Declare Function CallV Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, A() As Variant) As LongPtr
Private Declare Function SafeArrayCreate Lib "oleaut32" (ByVal VT As Integer, ByVal Dims As Long, Bounds As Long) As LongPtr
Private Declare Function SafeArrayRedim Lib "oleaut32" (ByVal P As LongPtr, Bound As Long) As Long
Private Declare Function SysAllocString Lib "oleaut32" (ByVal P As LongPtr) As LongPtr
Private Declare Function TextLength Lib "kernel32" Alias "lstrlenW" (ByVal P As LongPtr) As Long

Private Seen As String
Private T As String
Private B4 As String

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Dim P As LongPtr, D As LongPtr, B(1) As Long, NP As LongPtr
  P = PeekLongPtr(LParam)
  If (P <> 0) Then D = PeekLongPtr(P + 16)
  Select Case Message
    Case 1
      B(0) = 9: B(1) = 0
      Seen = "seen " & PeekInteger(P) & " " & PeekLong(P + 4) & " " & PeekLong(P + 24) & " " & PeekLong(P + 28) & " " & PeekLong(D + 8) & " " & Hex$(SafeArrayRedim(P, B(0)))
      PokeLong D + 4, 99
    Case 2
      B(0) = 2: B(1) = 5
      NP = SafeArrayCreate(3, 1, B(0))
      PokeLong PeekLongPtr(NP + 16), 55
      PokeLong PeekLongPtr(NP + 16) + 4, 66
      PokeLongLong LParam, NP
    Case 3
      PokeLongLong LParam, 0
    Case 4
      B(0) = 1: B(1) = 0
      PokeLongLong LParam, SafeArrayCreate(2, 1, B(0))
    Case 5
      Seen = "text " & TextLength(PeekLongPtr(D)) & " " & TextLength(PeekLongPtr(D + 8))
      PokeLongLong D, StrPtr(T)
    Case 6
      B(0) = 1: B(1) = 0
      NP = SafeArrayCreate(8, 1, B(0))
      PokeLongLong PeekLongPtr(NP + 16), SysAllocString(StrPtr(B4))
      PokeLongLong LParam, NP
    Case 7
      B(0) = 1: B(1) = 0
      PokeLongLong LParam, SafeArrayCreate(12, 1, B(0))
  End Select
End Function

Sub Main()
  Dim L() As Long, F(1 To 3) As Long, S() As String, V() As Variant, I As Long
  Console.Show
  T = "other": B4 = "bstr"
  ReDim L(3)
  For I = 0 To 3: L(I) = 10 + I: Next I
  Call CallL(AddressOf Proc, 0, 1, 0, L)
  Console.WriteLine Seen & " " & L(1)
  Call CallL(AddressOf Proc, 0, 2, 0, L)
  Console.WriteLine "replaced " & LBound(L) & " " & UBound(L) & " " & L(5) & " " & L(6)
  L(6) = 67
  ReDim Preserve L(5 To 7)
  Console.WriteLine "own " & L(6) & " " & L(7)
  On Error Resume Next
  Call CallL(AddressOf Proc, 0, 3, 0, L)
  Console.WriteLine "emptied " & Err.Number
  I = UBound(L)
  Console.WriteLine "ubound " & Err.Number
  Err.Clear
  ReDim L(1)
  L(1) = 4
  Call CallL(AddressOf Proc, 0, 4, 0, L)
  Console.WriteLine "mismatch " & Err.Number & " " & UBound(L) & " " & L(1)
  Err.Clear
  F(1) = 1: F(2) = 2: F(3) = 3
  Call CallL(AddressOf Proc, 0, 1, 0, F)
  Console.WriteLine "fixed " & Seen & " " & F(2)
  Call CallL(AddressOf Proc, 0, 2, 0, F)
  Console.WriteLine "fixed replaced " & Err.Number & " " & LBound(F) & " " & UBound(F) & " " & F(3)
  Err.Clear
  Call CallL(AddressOf Proc, 0, 3, 0, F)
  Console.WriteLine "fixed emptied " & Err.Number & " " & UBound(F)
  Err.Clear
  ReDim L(5000000000# To 5000000001#)
  Seen = ""
  Call CallL(AddressOf Proc, 0, 1, 0, L)
  Console.WriteLine "large " & Err.Number & " [" & Seen & "] " & UBound(L)
  Err.Clear
  On Error GoTo 0
  ReDim S(1)
  S(0) = "abc": S(1) = "de"
  Call CallS(AddressOf Proc, 0, 5, 0, S)
  Console.WriteLine Seen & " " & S(0) & " " & S(1) & " " & (StrPtr(S(0)) <> StrPtr(T))
  Call CallS(AddressOf Proc, 0, 6, 0, S)
  Console.WriteLine "strings " & UBound(S) & " " & S(0)
  S(0) = S(0) & "!"
  Console.WriteLine "own " & S(0)
  ReDim V(1)
  V(0) = "x"
  On Error Resume Next
  Call CallV(AddressOf Proc, 0, 7, 0, V)
  Console.WriteLine "variants " & Err.Number & " " & UBound(V) & " " & V(0)
End Sub
