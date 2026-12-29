Option Explicit

Private Type TS
  N As Long
  S() As String
End Type

Private Type TR
  Name As String
  V() As Long
End Type

Private Type TList
  Head As Long
  R() As TR
End Type

Private Declare Function CallS Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, Record As TS) As LongPtr
Private Declare Function CallO Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, Record As TList) As LongPtr
Private Declare Function SafeArrayDestroy Lib "oleaut32" (ByVal P As LongPtr) As Long
Private Declare Function SafeArrayCreate Lib "oleaut32" (ByVal VT As Integer, ByVal Dims As Long, Bounds As Long) As LongPtr
Private Declare Function SafeArrayAllocDescriptor Lib "oleaut32" (ByVal Dims As Long, Result As LongPtr) As Long
Private Declare Function SafeArrayAllocData Lib "oleaut32" (ByVal P As LongPtr) As Long
Private Declare Function SysAllocString Lib "oleaut32" (ByVal P As LongPtr) As LongPtr
Private Declare Function TextLength Lib "kernel32" Alias "lstrlenW" (ByVal P As LongPtr) As Long

Private Seen As String
Private T As String
Private B2 As String
Private B3 As String

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Dim P As LongPtr, D As LongPtr, B(1) As Long, NP As LongPtr, E As LongPtr
  P = PeekLongPtr(LParam + 8)
  Select Case Message
    Case 1
      D = PeekLongPtr(P + 16)
      Seen = "texts " & TextLength(PeekLongPtr(D)) & " " & TextLength(PeekLongPtr(D + 8)) & " " & PeekLong(P + 4) & " " & Hex$(SafeArrayDestroy(P))
      PokeLongLong D, StrPtr(T)
      PokeLongLong D + 16, 0
    Case 2
      B(0) = 2: B(1) = 5
      NP = SafeArrayCreate(8, 1, B(0))
      D = PeekLongPtr(NP + 16)
      PokeLongLong D, SysAllocString(StrPtr(T))
      PokeLongLong D + 8, SysAllocString(StrPtr(B2))
      PokeLongLong (LParam + 8), NP
    Case 3
      PokeLongLong (LParam + 8), 0
    Case 4
      B(0) = 1: B(1) = 0
      NP = SafeArrayCreate(3, 1, B(0))
      PokeLongLong (LParam + 8), NP
    Case 5
      D = PeekLongPtr(P + 16)
      Seen = "records " & PeekLong(P + 4) & " " & TextLength(PeekLongPtr(D + 16)) & " " & Hex$(SafeArrayDestroy(PeekLongPtr(D + 24)))
      PokeLongLong D + 16, StrPtr(T)
      B(0) = 2: B(1) = 3
      NP = SafeArrayCreate(3, 1, B(0))
      PokeLong PeekLongPtr(NP + 16) + 4, 34
      PokeLongLong D + 8, NP
    Case 6
      Call SafeArrayAllocDescriptor(1, NP)
      PokeLong NP + 4, 16
      PokeLong NP + 24, 2
      PokeLong NP + 28, 10
      Call SafeArrayAllocData(NP)
      D = PeekLongPtr(NP + 16)
      PokeLongLong D, 0: PokeLongLong D + 8, 0
      PokeLongLong D + 16, SysAllocString(StrPtr(B3))
      B(0) = 1: B(1) = 7
      E = SafeArrayCreate(3, 1, B(0))
      PokeLong PeekLongPtr(E + 16), 77
      PokeLongLong D + 24, E
      PokeLongLong (LParam + 8), NP
  End Select
End Function

Sub Main()
  Dim X As TS, Y As TList, Old As LongPtr
  Console.Show
  T = "other"
  B2 = "bstr": B3 = "eleven"
  ReDim X.S(2)
  X.S(0) = "abc": X.S(1) = "defg": X.S(2) = "hi"
  Call CallS(AddressOf Proc, 0, 1, 0, X)
  Console.WriteLine Seen
  Console.WriteLine "after " & X.S(0) & " " & X.S(1) & " [" & X.S(2) & "] " & (StrPtr(X.S(0)) <> StrPtr(T))
  Mid$(X.S(0), 1, 1) = "O"
  Console.WriteLine "own " & X.S(0) & " " & T
  Call CallS(AddressOf Proc, 0, 2, 0, X)
  Console.WriteLine "replaced " & LBound(X.S) & " " & UBound(X.S) & " " & X.S(5) & " " & X.S(6) & " " & Len(X.S(6))
  X.S(6) = X.S(6) & "!"
  ReDim Preserve X.S(5 To 7)
  X.S(7) = "new"
  Console.WriteLine "own " & X.S(5) & " " & X.S(6) & " " & X.S(7)
  On Error Resume Next
  Call CallS(AddressOf Proc, 0, 4, 0, X)
  Console.WriteLine "mismatch " & Err.Number & " " & UBound(X.S) & " " & X.S(6)
  Err.Clear
  Call CallS(AddressOf Proc, 0, 3, 0, X)
  Console.WriteLine "emptied " & Err.Number
  Old = UBound(X.S)
  Console.WriteLine "ubound " & Err.Number
  Err.Clear
  On Error GoTo 0
  ReDim Y.R(1)
  Y.R(0).Name = "zero": Y.R(1).Name = "one"
  ReDim Y.R(1).V(4)
  Call CallO(AddressOf Proc, 0, 5, 0, Y)
  Console.WriteLine Seen
  Console.WriteLine "records " & Y.R(0).Name & " " & Y.R(1).Name & " " & LBound(Y.R(0).V) & " " & UBound(Y.R(0).V) & " " & Y.R(0).V(4) & " " & UBound(Y.R(1).V)
  Call CallO(AddressOf Proc, 0, 6, 0, Y)
  Console.WriteLine "replaced " & LBound(Y.R) & " " & UBound(Y.R) & " [" & Y.R(10).Name & "] " & Y.R(11).Name & " " & LBound(Y.R(11).V) & " " & Y.R(11).V(7)
  Y.R(11).Name = Y.R(11).Name & "!"
  ReDim Preserve Y.R(11).V(7 To 8)
  Console.WriteLine "own " & Y.R(11).Name & " " & UBound(Y.R(11).V) & " " & Y.R(11).V(7)
End Sub
