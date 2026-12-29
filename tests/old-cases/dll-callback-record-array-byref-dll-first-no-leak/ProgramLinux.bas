Attribute VB_Name = "Program"
Option Explicit

'Linux's version: the C library's bsearch calls the procedure back, the variable its key.
'While a DLL call holds a record or an array ByRef, the DLL (its callback standing in, writing into what the DLL
'got) points one of their Strings at text of its own, then the callback assigns a String of 500 characters to it
'(0.0.288): after the call the String holds a copy of the DLL's text (what the DLL changed goes into the place), the
'program's String and the callback's are freed, and the DLL's text is not. 100000 rounds on a record's member, an
'array's element and an array's record's member, in 32 MB, each String$ checked: a lost String fills the memory,
'and then a String$ fails and the round counts as wrong. Exit 1 when every round was right.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallA Lib "libc.so.6" Alias "bsearch" (A() As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallR Lib "libc.so.6" Alias "bsearch" (R As Pair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallP Lib "libc.so.6" Alias "bsearch" (P() As Pair, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function PokePtr Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekPtr Lib "libc.so.6" Alias "memmove" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr

Private A() As String
Private R As Pair
Private P() As Pair
Private Mode As Long
Private Bad As Long
Private Buf(0 To 23) As Byte

'Returns the address of text of its own, as a DLL would point a String at: "dll", its length before it.
Function DllText() As LongPtr
  Buf(0) = 6
  Buf(8) = 100
  Buf(10) = 108
  Buf(12) = 108
  DllText = VarPtr(Buf(8))
End Function

'Returns the address of element Index (Size bytes each) of the array a DLL got as the address of its variable
'(Held): the variable holds the array's SAFEARRAY, whose elements' address is 16 bytes into it.
Function ElementOf(ByVal Held As LongPtr, ByVal Index As Long, ByVal Size As Long) As LongPtr
  Dim Block As LongPtr
  Dim Data As LongPtr
  Call PeekPtr(Block, Held, 8)
  Call PeekPtr(Data, (Block + 16), 8)
  ElementOf = (Data + (Index * Size))
End Function

'Called back while the DLL holds R, A or P (Mode 0 to 2): points the String the DLL got at the DLL's text, then
'assigns the program's String (counted wrong when that String$ fails).
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  If (Mode = 0) Then
    Call PokePtr((Key + 8), DllText(), 8)
    R.S = String$(500, "a")
    If (Len(R.S) <> 500) Then Bad = (Bad + 1)
  ElseIf (Mode = 1) Then
    Call PokePtr(ElementOf(Key, 1, 8), DllText(), 8)
    A(1) = String$(500, "a")
    If (Len(A(1)) <> 500) Then Bad = (Bad + 1)
  Else
    Call PokePtr((ElementOf(Key, 1, 16) + 8), DllText(), 8)
    P(1).S = String$(500, "a")
    If (Len(P(1).S) <> 500) Then Bad = (Bad + 1)
  End If
  Proc = 0
End Function

Function Main() As Long
  Dim I As Long
  ReDim A(0 To 2)
  ReDim P(0 To 2)
  For I = 1 To 100000
    Mode = (I Mod 3)
    If (Mode = 0) Then
      R.S = String$(400, "r")
      If (Len(R.S) <> 400) Then Bad = (Bad + 1)
      Call CallR(R, 0, 1, 8, AddressOf Proc)
      If (R.S <> "dll") Then Bad = (Bad + 1)
    ElseIf (Mode = 1) Then
      A(1) = String$(400, "r")
      If (Len(A(1)) <> 400) Then Bad = (Bad + 1)
      Call CallA(A, 0, 1, 8, AddressOf Proc)
      If (A(1) <> "dll") Then Bad = (Bad + 1)
    Else
      P(1).S = String$(400, "r")
      If (Len(P(1).S) <> 400) Then Bad = (Bad + 1)
      Call CallP(P, 0, 1, 8, AddressOf Proc)
      If (P(1).S <> "dll") Then Bad = (Bad + 1)
    End If
  Next I
  If (Bad = 0) Then Main = 1
End Function
