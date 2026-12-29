Option Explicit
Private Declare Function SafeArrayGetDim Lib "oleaut32" (ByVal P As LongPtr) As Long
Private Declare Function SafeArrayGetElemsize Lib "oleaut32" (ByVal P As LongPtr) As Long
Private Declare Function SafeArrayGetLBound Lib "oleaut32" (ByVal P As LongPtr, ByVal D As Long, Bound As Long) As Long
Private Declare Function SafeArrayGetUBound Lib "oleaut32" (ByVal P As LongPtr, ByVal D As Long, Bound As Long) As Long
Private Declare Function SafeArrayPtrOfIndex Lib "oleaut32" (ByVal P As LongPtr, Indexes As Long, Address As LongPtr) As Long
Private Declare Function SafeArrayLock Lib "oleaut32" (ByVal P As LongPtr) As Long
Private Declare Function SafeArrayUnlock Lib "oleaut32" (ByVal P As LongPtr) As Long

Private Type Holder
  A() As Long
End Type

Private Type ByteHolder
  B() As Byte
End Type

Private Type TextHolder
  T() As String
End Type

Function Shape(ByVal P As LongPtr) As String
  Dim D As Long, L As Long, U As Long, R1 As Long, R2 As Long
  Shape = "dims " & SafeArrayGetDim(P) & " size " & SafeArrayGetElemsize(P)
  For D = 1 To SafeArrayGetDim(P)
    R1 = SafeArrayGetLBound(P, D, L)
    R2 = SafeArrayGetUBound(P, D, U)
    Shape = Shape & " (" & L & " To " & U & IIf((R1 Or R2) <> 0, " failed", "") & ")"
  Next D
End Function

Sub Main()
  Dim H As Holder, BH As ByteHolder, TH As TextHolder, P As LongPtr, V As Variant
  Dim I(1) As Long, Address As LongPtr, R As Long
  Console.Show
  ReDim H.A(-2 To 3, 5 To 10)
  P = PeekLongPtr(VarPtr(H))
  Console.WriteLine "two " & Shape(P)
  I(0) = 1: I(1) = 7
  R = SafeArrayPtrOfIndex(P, I(0), Address)
  Console.WriteLine "element " & R & " " & (Address = VarPtr(H.A(1, 7)))
  ReDim Preserve H.A(-2 To 3, 5 To 20)
  P = PeekLongPtr(VarPtr(H))
  Console.WriteLine "preserve " & Shape(P)
  Call SafeArrayLock(P)
  On Error Resume Next
  ReDim H.A(1 To 2, 1 To 2)
  Console.WriteLine "locked " & Err.Number & " " & UBound(H.A, 2)
  Err.Clear
  On Error GoTo 0
  Call SafeArrayUnlock(P)
  ReDim H.A(1 To 2, 1 To 2)
  Console.WriteLine "unlocked " & UBound(H.A, 2)
  V = Array(10, 20, 30)
  Console.WriteLine "variant " & Shape(PeekLongPtr(VarPtr(V) + 8))
  BH.B = "abc"
  Console.WriteLine "bytes " & Shape(PeekLongPtr(VarPtr(BH)))
  TH.T = Split("a,b,c,d", ",")
  Console.WriteLine "split " & Shape(PeekLongPtr(VarPtr(TH)))
  ReDim H.A(5000000000# To 5000000002#)
  Console.WriteLine "large " & LBound(H.A) & " " & UBound(H.A)
  Erase H.A
  Console.WriteLine "erased " & (PeekLongPtr(VarPtr(H)) = 0)
End Sub
