Attribute VB_Name = "Program"
Option Explicit

'Linux's version: the C library's bsearch calls the procedure back, the record or array its key.
'A callback assigns a long String into a record or an array that the running DLL call holds ByRef (0.0.288): the
'callback's String is kept and the String the place held before the call is freed once, so nothing leaks. 100000
'rounds, each from a short text, on a record's member, an array's element and the member of an array's record, in
'32 MB (0.0.287 broke the heap). Exit 1 when every round gave the callback's String.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallR Lib "libc.so.6" Alias "bsearch" (R As Pair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallA Lib "libc.so.6" Alias "bsearch" (A() As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallP Lib "libc.so.6" Alias "bsearch" (P() As Pair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr

Private R As Pair
Private A() As String
Private P() As Pair
Private Mode As Long

'Called back while bsearch holds R, A or P ByRef: gives its String 500 characters.
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  If (Mode = 0) Then
    R.S = String$(500, "r")
  ElseIf (Mode = 1) Then
    A(1) = String$(500, "e")
  Else
    P(1).S = String$(500, "p")
  End If
  Proc = 0
End Function

Function Main() As Long
  Dim I As Long
  Dim Bad As Long
  ReDim A(0 To 2)
  ReDim P(0 To 2)
  For I = 1 To 100000
    Mode = (I Mod 3)
    If (Mode = 0) Then
      R.S = "t" & CStr(I Mod 10)
      Call CallR(R, 0, 1, 8, AddressOf Proc)
      If (Len(R.S) <> 500) Then Bad = (Bad + 1)
    ElseIf (Mode = 1) Then
      A(1) = "t" & CStr(I Mod 10)
      Call CallA(A, 0, 1, 8, AddressOf Proc)
      If (Len(A(1)) <> 500) Then Bad = (Bad + 1)
    Else
      P(1).S = "t" & CStr(I Mod 10)
      Call CallP(P, 0, 1, 8, AddressOf Proc)
      If (Len(P(1).S) <> 500) Then Bad = (Bad + 1)
    End If
  Next I
  If (Bad = 0) Then Main = 1
End Function
