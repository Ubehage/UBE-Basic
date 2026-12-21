Attribute VB_Name = "Program"
Option Explicit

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

Private Declare Function CallA Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, A() As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CallR Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, R As Pair, ByVal W As LongPtr) As LongPtr
Private Declare Function CallP Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, P() As Pair, ByVal W As LongPtr) As LongPtr
Private Declare Sub PokePtr Lib "kernel32" Alias "RtlMoveMemory" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr)
Private Declare Sub PeekPtr Lib "kernel32" Alias "RtlMoveMemory" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr)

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
Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  If (Mode = 0) Then
    Call PokePtr((WParam + 8), DllText(), 8)
    R.S = String$(500, "a")
    If (Len(R.S) <> 500) Then Bad = (Bad + 1)
  ElseIf (Mode = 1) Then
    Call PokePtr(ElementOf(WParam, 1, 8), DllText(), 8)
    A(1) = String$(500, "a")
    If (Len(A(1)) <> 500) Then Bad = (Bad + 1)
  Else
    Call PokePtr((ElementOf(WParam, 1, 16) + 8), DllText(), 8)
    P(1).S = String$(500, "a")
    If (Len(P(1).S) <> 500) Then Bad = (Bad + 1)
  End If
  Proc = 1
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
      Call CallR(AddressOf Proc, 0, 1, R, 0)
      If (R.S <> "dll") Then Bad = (Bad + 1)
    ElseIf (Mode = 1) Then
      A(1) = String$(400, "r")
      If (Len(A(1)) <> 400) Then Bad = (Bad + 1)
      Call CallA(AddressOf Proc, 0, 1, A, 0)
      If (A(1) <> "dll") Then Bad = (Bad + 1)
    Else
      P(1).S = String$(400, "r")
      If (Len(P(1).S) <> 400) Then Bad = (Bad + 1)
      Call CallP(AddressOf Proc, 0, 1, P, 0)
      If (P(1).S <> "dll") Then Bad = (Bad + 1)
    End If
  Next I
  If (Bad = 0) Then Main = 1
End Function
