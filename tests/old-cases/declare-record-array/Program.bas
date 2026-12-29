Option Explicit

Private Type TA
  N As Long
  A() As Long
  Tail As Integer
End Type

Private Declare Function CallWindowProcW Lib "user32" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, Record As TA) As LongPtr
Private Declare Function SafeArrayRedim Lib "oleaut32" (ByVal P As LongPtr, Bound As Long) As Long
Private Declare Function SafeArrayDestroy Lib "oleaut32" (ByVal P As LongPtr) As Long
Private Declare Function SafeArrayCreate Lib "oleaut32" (ByVal VT As Integer, ByVal Dims As Long, Bounds As Long) As LongPtr
Private Declare Function SafeArrayGetUBound Lib "oleaut32" (ByVal P As LongPtr, ByVal D As Long, Bound As Long) As Long

Private Seen As String

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Dim P As LongPtr, B(1) As Long, U As Long, NP As LongPtr, D As LongPtr
  P = PeekLongPtr(LParam + 8)
  Select Case Message
    Case &H8001
      Call SafeArrayGetUBound(P, 1, U)
      B(0) = 50: B(1) = 0
      Seen = "ubound " & U & " elem " & PeekLong(PeekLongPtr(P + 16) + 8) & " redim " & Hex$(SafeArrayRedim(P, B(0))) & " destroy " & Hex$(SafeArrayDestroy(P)) & " locks " & PeekLong(P + 8)
      PokeLong PeekLongPtr(P + 16), 99
    Case &H8002
      B(0) = 3: B(1) = 7
      NP = SafeArrayCreate(3, 1, B(0))
      D = PeekLongPtr(NP + 16)
      PokeLong D, 70: PokeLong D + 4, 80: PokeLong D + 8, 90
      PokeLongLong (LParam + 8), NP
    Case &H8003
      B(0) = 2: B(1) = 0
      NP = SafeArrayCreate(2, 1, B(0))
      PokeLongLong (LParam + 8), NP
    Case &H8004
      Seen = "called " & (P = 0)
  End Select
End Function

Sub Main()
  Dim R As TA
  Console.Show
  R.N = 5: R.Tail = 6
  ReDim R.A(1 To 4)
  R.A(3) = 33
  Call CallWindowProcW(AddressOf Proc, 0, &H8001, 0, R)
  Console.WriteLine Seen
  Console.WriteLine "after " & R.A(1) & " " & UBound(R.A) & " " & R.N & " " & R.Tail
  ReDim Preserve R.A(1 To 6)
  Console.WriteLine "redim " & UBound(R.A)
  Call CallWindowProcW(AddressOf Proc, 0, &H8002, 0, R)
  Console.WriteLine "taken " & LBound(R.A) & " " & UBound(R.A) & " " & R.A(7) & " " & R.A(8) & " " & R.A(9)
  ReDim Preserve R.A(7 To 10)
  R.A(10) = 100
  Console.WriteLine "own " & R.A(10) & " " & R.A(9)
  On Error Resume Next
  Call CallWindowProcW(AddressOf Proc, 0, &H8003, 0, R)
  Console.WriteLine "mismatch " & Err.Number & " " & LBound(R.A) & " " & UBound(R.A) & " " & R.A(10)
  Err.Clear
  ReDim R.A(5000000000# To 5000000001#)
  Seen = ""
  Call CallWindowProcW(AddressOf Proc, 0, &H8004, 0, R)
  Console.WriteLine "large " & Err.Number & " [" & Seen & "] " & LBound(R.A)
  Err.Clear
  Erase R.A
  Call CallWindowProcW(AddressOf Proc, 0, &H8004, 0, R)
  Console.WriteLine "empty " & Err.Number & " " & Seen
End Sub
