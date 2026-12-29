Option Explicit

Private Type TR
  Name As String
  V() As Long
End Type

Private Declare Function CallR Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, A() As TR) As LongPtr
Private Declare Function SafeArrayCreate Lib "oleaut32" (ByVal VT As Integer, ByVal Dims As Long, Bounds As Long) As LongPtr
Private Declare Function SafeArrayAllocDescriptor Lib "oleaut32" (ByVal Dims As Long, Result As LongPtr) As Long
Private Declare Function SafeArrayAllocData Lib "oleaut32" (ByVal P As LongPtr) As Long
Private Declare Function SysAllocString Lib "oleaut32" (ByVal P As LongPtr) As LongPtr
Private Declare Function TextLength Lib "kernel32" Alias "lstrlenW" (ByVal P As LongPtr) As Long

Private Seen As String
Private T As String
Private B3 As String

Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Dim P As LongPtr, D As LongPtr, B(1) As Long, NP As LongPtr
  P = PeekLongPtr(LParam)
  Select Case Message
    Case 1
      D = PeekLongPtr(P + 16)
      Seen = "seen " & PeekLong(P + 4) & " " & PeekLong(P + 24) & " " & TextLength(PeekLongPtr(D)) & " " & PeekLongPtr(D + 8)
      PokeLongLong D + 16, StrPtr(T)
      B(0) = 2: B(1) = 0
      NP = SafeArrayCreate(3, 1, B(0))
      PokeLong PeekLongPtr(NP + 16) + 4, 34
      PokeLongLong D + 8, NP
    Case 2
      Call SafeArrayAllocDescriptor(1, NP)
      PokeLong NP + 4, 16
      PokeLong NP + 24, 2
      PokeLong NP + 28, 10
      Call SafeArrayAllocData(NP)
      D = PeekLongPtr(NP + 16)
      PokeLongLong D, SysAllocString(StrPtr(B3)): PokeLongLong D + 8, 0
      PokeLongLong D + 16, 0: PokeLongLong D + 24, 0
      PokeLongLong LParam, NP
  End Select
End Function

Sub Main()
  Dim R() As TR
  Console.Show
  T = "other": B3 = "new"
  ReDim R(1)
  R(0).Name = "abc"
  Call CallR(AddressOf Proc, 0, 1, 0, R)
  Console.WriteLine Seen
  Console.WriteLine "in place " & R(0).Name & " " & R(1).Name & " " & (StrPtr(R(1).Name) <> StrPtr(T)) & " " & UBound(R(0).V) & " " & R(0).V(1)
  R(0).V(1) = 35
  ReDim Preserve R(0).V(2)
  Console.WriteLine "own " & R(0).V(1)
  Call CallR(AddressOf Proc, 0, 2, 0, R)
  Console.WriteLine "replaced " & LBound(R) & " " & UBound(R) & " " & R(10).Name & " [" & R(11).Name & "]"
  R(10).Name = R(10).Name & "!"
  ReDim Preserve R(10 To 12)
  Console.WriteLine "own " & R(10).Name
End Sub
