Attribute VB_Name = "Program"
Option Explicit

'While a DLL call holds a record's dynamic array (the record, the array itself, or one of its elements), the callback
'copies another record over the record that holds it, or Erases a fixed array of such records: no error, the
'program's new value stays (VB6, measured for a ByRef element: dyn-type-lock). ReDim or Erase of the array of records
'it is in (also by assigning an array), or ReDim of the held array itself: error 10, nothing changed. 200 rounds.
'(0.0.288; 0.0.287 crashed.)

Private Type Box
  N As Long
  S As String
  Items() As String
End Type

Private Type Outer
  Inner As Box
  More(0 To 1) As Box
End Type

Private Declare Function CallB Lib "libc.so.6" Alias "bsearch" (B As Box, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallA Lib "libc.so.6" Alias "bsearch" (A() As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallS Lib "libc.so.6" Alias "bsearch" (S As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr

Private B As Box
Private Other As Box
Private F(0 To 2) As Box
Private P() As Box
Private O As Outer
Private O2 As Outer
Private Errs As String
Private Which As Long

Function MakeBox() As Box
  MakeBox.S = "made"
  ReDim MakeBox.Items(0 To 0)
End Function

Sub Act()
  On Error Resume Next
  Select Case Which
    Case 1
      B = Other
    Case 2
      Erase F
    Case 3
      F(1) = Other
    Case 4
      ReDim P(0 To 3)
    Case 5
      Erase P
    Case 6
      ReDim Preserve P(0 To 0)
    Case 7
      P(1) = Other
    Case 8
      O = O2
    Case 9
      O.Inner = Other
    Case 10
      B = MakeBox()
    Case 11
      ReDim B.Items(0 To 1)
    Case 12
      P = Spare()
  End Select
  If (Len(Errs) = 0) Then Errs = CStr(Which) & ":" & CStr(Err.Number) & " "
End Sub

Function Spare() As Box()
  Dim Q() As Box
  ReDim Q(0 To 0)
  Spare = Q
End Function

Function Count(A() As String) As String
  On Error Resume Next
  Count = "none"
  Count = CStr(UBound(A)) & "[" & A(2) & "]"
End Function

Sub Main()
  Dim I As Long
  Console.Show
  ReDim Other.Items(0 To 0)
  Other.Items(0) = "o"
  Other.S = "other"
  ReDim O2.Inner.Items(0 To 0)
  For Which = 1 To 12
    Errs = ""
    For I = 1 To 200
      ReDim B.Items(0 To 9)
      B.Items(2) = String$(5, "b")
      ReDim F(1).Items(0 To 9)
      F(1).Items(2) = String$(5, "f")
      ReDim P(0 To 2)
      ReDim P(1).Items(0 To 9)
      P(1).Items(2) = String$(5, "p")
      ReDim O.Inner.Items(0 To 9)
      O.Inner.Items(2) = String$(5, "i")
      Select Case Which
        Case 1, 10, 11
          Call CallB(B, 0, 1, 8, AddressOf Proc)
        Case 2, 3
          Call CallA(F(1).Items, 0, 1, 8, AddressOf Proc)
        Case 4, 5, 6, 7, 12
          Call CallA(P(1).Items, 0, 1, 8, AddressOf Proc)
        Case 8, 9
          Call CallS(O.Inner.Items(2), 0, 1, 8, AddressOf Proc)
      End Select
    Next I
    Console.WriteLine Errs & "B " & Count(B.Items) & " F " & Count(F(1).Items) & " P " & Count(P(1).Items) & " O " & Count(O.Inner.Items)
  Next Which
  Console.WriteLine "end"
End Sub

Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  Act
  Proc = 1
End Function
