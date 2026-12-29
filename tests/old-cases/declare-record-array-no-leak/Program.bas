Option Explicit

Private Type TL
  L() As Long
End Type

Private Declare Function CallWindowProcW Lib "user32" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, Record As TL) As LongPtr
Private Declare Function SafeArrayCreate Lib "oleaut32" (ByVal VT As Integer, ByVal Dims As Long, Bounds As Long) As LongPtr

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Dim B(1) As Long, NP As LongPtr
  B(0) = 1000: B(1) = Message
  NP = SafeArrayCreate(3, 1, B(0))
  PokeLong PeekLongPtr(NP + 16), Message
  PokeLongLong LParam, NP
End Function

Function Main() As Long
  Dim R As TL, I As Long
  On Error GoTo Failed
  For I = 1 To 200000
    ReDim R.L(999)
    Call CallWindowProcW(AddressOf Proc, 0, I, 0, R)
  Next I
  If ((LBound(R.L) = 200000) And (UBound(R.L) = 200999) And (R.L(200000) = 200000)) Then Main = 7
  Exit Function
Failed:
  Main = 100 + (I \ 10000)
End Function
