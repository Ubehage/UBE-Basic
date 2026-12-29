Option Explicit

Private Type TS
  S() As String
End Type

Private Type TR
  Name As String
  V() As Long
End Type

Private Type TList
  R() As TR
End Type

Private Declare Function CallS Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, Record As TS) As LongPtr
Private Declare Function CallO Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, Record As TList) As LongPtr
Private Declare Function SafeArrayCreate Lib "oleaut32" (ByVal VT As Integer, ByVal Dims As Long, Bounds As Long) As LongPtr
Private Declare Function SysAllocString Lib "oleaut32" (ByVal P As LongPtr) As LongPtr

Private T As String

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Dim D As LongPtr, B(1) As Long, NP As LongPtr, K As Long
  D = PeekLongPtr(PeekLongPtr(LParam) + 16)
  Select Case Message
    Case 1
      For K = 0 To 9
        PokeLongLong D + (K * 8), StrPtr(T)
      Next K
    Case 2
      B(0) = 10: B(1) = 0
      NP = SafeArrayCreate(8, 1, B(0))
      D = PeekLongPtr(NP + 16)
      For K = 0 To 9
        PokeLongLong D + (K * 8), SysAllocString(StrPtr(T))
      Next K
      PokeLongLong LParam, NP
    Case 3
      For K = 0 To 9
        PokeLongLong D + (K * 16), StrPtr(T)
        B(0) = 100: B(1) = 0
        PokeLongLong D + (K * 16) + 8, SafeArrayCreate(3, 1, B(0))
      Next K
  End Select
End Function

Function Main() As Long
  Dim X As TS, Y As TList, W As TS, I As Long, K As Long
  On Error GoTo Failed
  T = "other"
  ReDim W.S(9999)
  For I = 1 To 2000
    Call CallS(AddressOf Proc, 0, 4, 0, W)
  Next I
  For I = 1 To 40000
    ReDim X.S(9)
    For K = 0 To 9
      X.S(K) = String$(1000, "a")
    Next K
    Call CallS(AddressOf Proc, 0, 1 + (I Mod 2), 0, X)
    ReDim Y.R(9)
    For K = 0 To 9
      Y.R(K).Name = String$(1000, "b")
      ReDim Y.R(K).V(99)
    Next K
    Call CallO(AddressOf Proc, 0, 3, 0, Y)
  Next I
  If ((X.S(9) = "other") And (Y.R(9).Name = "other") And (UBound(Y.R(9).V) = 99) And (StrPtr(X.S(0)) <> StrPtr(T))) Then Main = 7
  Exit Function
Failed:
  Main = 100 + (I \ 10000)
End Function
