Attribute VB_Name = "Program"
Option Explicit

'Linux's version: the C library's bsearch calls the procedure back, the variable its key.
'While a DLL call holds a record or an array ByRef, its callback gives one of their Strings ByRef to another DLL
'(RtlMoveMemory standing in), which points it at text of its own (0.0.288): the inner call's take copies that text
'and frees the old String, and the outer call keeps the copy and frees nothing again (before the fix: 0xC0000374).
'A dynamic array's element, a record's member, and a member of an array's record; once and in 2000 rounds, then
'Strings made and freed to show that the heap is whole.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallA Lib "libc.so.6" Alias "bsearch" (A() As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallR Lib "libc.so.6" Alias "bsearch" (R As Pair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallP Lib "libc.so.6" Alias "bsearch" (P() As Pair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function SetPtr Lib "libc.so.6" Alias "memmove" (S As String, Src As LongPtr, ByVal N As LongPtr) As LongPtr

Private A() As String
Private R As Pair
Private P() As Pair
Private Mode As Long
Private Buf(0 To 23) As Byte

'Returns the address of text of its own, as a DLL would point a String at: "dll", its length before it.
Function DllText() As LongPtr
  Buf(0) = 6
  Buf(8) = 100
  Buf(10) = 108
  Buf(12) = 108
  DllText = VarPtr(Buf(8))
End Function

'Called back while the DLL holds A, R or P (Mode 0 to 2): gives one of their Strings to SetPtr.
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  Dim Q As LongPtr
  Q = DllText()
  If (Mode = 0) Then
    Call SetPtr(A(1), Q, 8)
  ElseIf (Mode = 1) Then
    Call SetPtr(R.S, Q, 8)
  Else
    Call SetPtr(P(1).S, Q, 8)
  End If
  Proc = 0
End Function

'Runs one round of Mode from T; tells whether the String holds the DLL's text after it.
Function Round(ByVal T As String) As Boolean
  If (Mode = 0) Then
    A(1) = T
    Call CallA(A, 0, 1, 8, AddressOf Proc)
    Round = (A(1) = "dll")
  ElseIf (Mode = 1) Then
    R.S = T
    Call CallR(R, 0, 1, 8, AddressOf Proc)
    Round = (R.S = "dll")
  Else
    P(1).S = T
    Call CallP(P, 0, 1, 8, AddressOf Proc)
    Round = (P(1).S = "dll")
  End If
End Function

Sub Main()
  Dim I As Long
  Dim Bad As Long
  Dim T As String
  Dim U As String
  Console.Show
  ReDim A(0 To 2)
  ReDim P(0 To 2)
  For I = 0 To 2
    Mode = I
    Console.WriteLine "mode " & CStr(I) & " " & CStr(Round(String$(2, "a")))
  Next I
  T = String$(2, "x")
  U = String$(2, "y")
  Console.WriteLine "T [" & T & "] U [" & U & "]"
  For I = 1 To 2000
    Mode = (I Mod 3)
    If Not Round(String$((I Mod 7), "q")) Then Bad = (Bad + 1)
  Next I
  For I = 1 To 100000
    T = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "rounds wrong " & CStr(Bad) & " " & CStr(Len(T))
End Sub
