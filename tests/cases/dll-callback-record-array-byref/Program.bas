Attribute VB_Name = "Program"
Option Explicit

'A callback assigns to Strings in a record or an array that the running DLL call holds ByRef (0.0.288): each
'keeps what the callback assigned, nothing is freed twice or leaked. A record with a String, one with a String and
'a dynamic String array, a dynamic String array, an array of records; then through a ByRef parameter, a whole
'record copied into an element, a With block, Erase of a record's fixed String array, and a String the DLL pointed
'at text of its own before the callback assigns it (the DLL's text taken after the call, as the DLL changed it;
'the callback's String freed, the DLL's text not); 2000 rounds of each, then Strings
'made and freed to show that the heap is whole. Leaks are measured in the -no-leak cases beside it.

Private Type Pair
  N As Long
  S As String
End Type

Private Type Box
  S As String
  L() As String
End Type

Private Type Fixed
  N As Long
  F(0 To 1) As String
End Type

Private Declare Function CallR Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, R As Pair, ByVal W As LongPtr) As LongPtr
Private Declare Function CallB Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, B As Box, ByVal W As LongPtr) As LongPtr
Private Declare Function CallA Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, A() As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CallP Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, P() As Pair, ByVal W As LongPtr) As LongPtr
Private Declare Function CallX Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, X As Fixed, ByVal W As LongPtr) As LongPtr
Private Declare Sub PokePtr Lib "kernel32" Alias "RtlMoveMemory" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr)
Private Declare Sub PeekPtr Lib "kernel32" Alias "RtlMoveMemory" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr)

Private R As Pair
Private B As Box
Private A() As String
Private P() As Pair
Private X As Fixed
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

'Puts "byref" before a String given ByRef.
Sub Mark(S As String)
  S = "byref" & S
End Sub

'Returns the address of element Index (Size bytes each) of the array a DLL got as the address of its variable
'(Held): the variable holds the array's SAFEARRAY, whose elements' address is 16 bytes into it.
Function ElementOf(ByVal Held As LongPtr, ByVal Index As Long, ByVal Size As Long) As LongPtr
  Dim Block As LongPtr
  Dim Data As LongPtr
  Call PeekPtr(Block, Held, 8)
  Call PeekPtr(Data, (Block + 16), 8)
  ElementOf = (Data + (Index * Size))
End Function

'Called back while CallWindowProcW holds R, B, A, P or X ByRef (Mode 1 to 10; in 9 and 10 the callback stands in for the DLL first, pointing the String it got at
'text of its own; the assignment then replaces the program's String, and the DLL's text is taken after the call).
Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Dim Q As Pair
  If (Mode = 1) Then
    R.S = "rec" & R.S
  ElseIf (Mode = 2) Then
    B.S = "box" & B.S
    B.L(1) = "list" & B.L(1)
  ElseIf (Mode = 3) Then
    A(1) = "elem" & A(1)
  ElseIf (Mode = 4) Then
    P(1).S = "pair" & P(1).S
  ElseIf (Mode = 5) Then
    Mark A(2)
    Mark R.S
  ElseIf (Mode = 6) Then
    Q.S = "copy" & P(2).S
    P(2) = Q
  ElseIf (Mode = 7) Then
    With P(0)
      .S = "with" & .S
    End With
  ElseIf (Mode = 8) Then
    X.F(0) = "fix" & X.F(0)
    Erase X.F
    X.F(1) = "after"
  ElseIf (Mode = 9) Then
    Call PokePtr(ElementOf(WParam, 1, 8), DllText(), 8)
    A(1) = "after"
  ElseIf (Mode = 10) Then
    Call PokePtr((WParam + 8), DllText(), 8)
    R.S = "after"
  End If
  Proc = 1
End Function

'Runs one round of Mode with T in the Strings it changes; tells whether each kept what the callback left.
Function Round(ByVal T As String) As Boolean
  If (Mode = 1) Then
    R.S = T
    Call CallR(AddressOf Proc, 0, 1, R, 0)
    Round = (R.S = ("rec" & T))
  ElseIf (Mode = 2) Then
    B.S = T
    B.L(1) = T
    Call CallB(AddressOf Proc, 0, 1, B, 0)
    Round = ((B.S = ("box" & T)) And (B.L(1) = ("list" & T)))
  ElseIf (Mode = 3) Then
    A(1) = T
    Call CallA(AddressOf Proc, 0, 1, A, 0)
    Round = (A(1) = ("elem" & T))
  ElseIf (Mode = 4) Then
    P(1).S = T
    Call CallP(AddressOf Proc, 0, 1, P, 0)
    Round = (P(1).S = ("pair" & T))
  ElseIf (Mode = 5) Then
    A(2) = T
    R.S = T
    Call CallA(AddressOf Proc, 0, 1, A, 0)
    Call CallR(AddressOf Proc, 0, 1, R, 0)
    Round = ((A(2) = ("byrefbyref" & T)) And (R.S = ("byrefbyref" & T)))
  ElseIf (Mode = 6) Then
    P(2).S = T
    P(2).N = 5
    Call CallP(AddressOf Proc, 0, 1, P, 0)
    Round = ((P(2).S = ("copy" & T)) And (P(2).N = 0))
  ElseIf (Mode = 7) Then
    P(0).S = T
    Call CallP(AddressOf Proc, 0, 1, P, 0)
    Round = (P(0).S = ("with" & T))
  ElseIf (Mode = 8) Then
    X.F(0) = T
    X.F(1) = T
    Call CallX(AddressOf Proc, 0, 1, X, 0)
    Round = ((X.F(0) = "") And (X.F(1) = "after"))
  ElseIf (Mode = 9) Then
    A(1) = T
    Call CallA(AddressOf Proc, 0, 1, A, 0)
    Round = (A(1) = "dll")
  Else
    R.S = T
    Call CallR(AddressOf Proc, 0, 1, R, 0)
    Round = (R.S = "dll")
  End If
End Function

Sub Main()
  Dim I As Long
  Dim Bad As Long
  Dim T As String
  Console.Show
  ReDim B.L(0 To 2)
  ReDim A(0 To 2)
  ReDim P(0 To 2)
  Mode = 1
  R.S = "r0"
  Call CallR(AddressOf Proc, 0, 1, R, 0)
  Console.WriteLine "record [" & R.S & "]"
  Mode = 2
  B.S = "b0"
  B.L(1) = "l0"
  Call CallB(AddressOf Proc, 0, 1, B, 0)
  Console.WriteLine "record with array [" & B.S & "] [" & B.L(1) & "]"
  Mode = 3
  A(1) = "a0"
  Call CallA(AddressOf Proc, 0, 1, A, 0)
  Console.WriteLine "array [" & A(1) & "]"
  Mode = 4
  P(1).S = "p0"
  Call CallP(AddressOf Proc, 0, 1, P, 0)
  Console.WriteLine "array of records [" & P(1).S & "]"
  Mode = 5
  A(2) = "a2"
  Call CallA(AddressOf Proc, 0, 1, A, 0)
  R.S = "r5"
  Call CallR(AddressOf Proc, 0, 1, R, 0)
  Console.WriteLine "byref [" & A(2) & "] [" & R.S & "]"
  Mode = 6
  P(2).S = "p2"
  Call CallP(AddressOf Proc, 0, 1, P, 0)
  Console.WriteLine "record copied [" & P(2).S & "]"
  Mode = 7
  P(0).S = "p0"
  Call CallP(AddressOf Proc, 0, 1, P, 0)
  Console.WriteLine "with [" & P(0).S & "]"
  Mode = 8
  X.F(0) = "x0"
  X.F(1) = "x1"
  Call CallX(AddressOf Proc, 0, 1, X, 0)
  Console.WriteLine "erase [" & X.F(0) & "] [" & X.F(1) & "]"
  Mode = 9
  A(1) = "a9"
  Call CallA(AddressOf Proc, 0, 1, A, 0)
  Mode = 10
  R.S = "r10"
  Call CallR(AddressOf Proc, 0, 1, R, 0)
  Console.WriteLine "dll first [" & A(1) & "] [" & R.S & "]"
  For I = 1 To 2000
    Mode = ((I Mod 10) + 1)
    If Not Round(String$((I Mod 5), "q")) Then Bad = (Bad + 1)
  Next I
  For I = 1 To 100000
    T = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "rounds wrong " & CStr(Bad) & " " & CStr(Len(T))
End Sub
