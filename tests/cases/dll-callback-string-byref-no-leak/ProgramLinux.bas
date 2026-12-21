Attribute VB_Name = "Program"
Option Explicit

'Linux's version: the C library's bsearch calls the procedure back, the variable's address its key.
'A callback assigns a long String to one the running DLL call holds ByRef (0.0.288): the callback's String is kept and
'the String the place held before the call is freed once, so nothing leaks. 100000 rounds, each from a short text, on
'a module String, a record's member and an array's element, in 32 MB (0.0.287 broke the heap). Exit
'1 when every round gave the callback's String.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallS Lib "libc.so.6" Alias "bsearch" (S As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr

Private G As String
Private R As Pair
Private A(0 To 2) As String
Private Mode As Long

'Called back while bsearch holds a String ByRef: gives it 500 characters.
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  If (Mode = 0) Then
    G = String$(500, "a")
  ElseIf (Mode = 1) Then
    R.S = String$(500, "r")
  Else
    A(1) = String$(500, "e")
  End If
  Proc = 0
End Function

Function Main() As Long
  Dim I As Long
  Dim Bad As Long
  For I = 1 To 100000
    Mode = (I Mod 3)
    If (Mode = 0) Then
      G = "t" & CStr(I Mod 10)
      Call CallS(G, 0, 1, 8, AddressOf Proc)
      If (Len(G) <> 500) Then Bad = (Bad + 1)
    ElseIf (Mode = 1) Then
      R.S = "t" & CStr(I Mod 10)
      Call CallS(R.S, 0, 1, 8, AddressOf Proc)
      If (Len(R.S) <> 500) Then Bad = (Bad + 1)
    Else
      A(1) = "t" & CStr(I Mod 10)
      Call CallS(A(1), 0, 1, 8, AddressOf Proc)
      If (Len(A(1)) <> 500) Then Bad = (Bad + 1)
    End If
  Next I
  If (Bad = 0) Then Main = 1
End Function
