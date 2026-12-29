Attribute VB_Name = "Program"
Option Explicit

'A callback assigns a long String into a record or an array that the running DLL call holds ByRef (0.0.288): the
'callback's String is kept and the String the place held before the call is freed once, so nothing leaks. 100000
'rounds, each from a short text, on a record's member, an array's element and the member of an array's record, in
'32 MB (0.0.287 broke the heap). Exit 1 when every round gave the callback's String.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallR Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, R As Pair, ByVal W As LongPtr) As LongPtr
Private Declare Function CallA Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, A() As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CallP Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, P() As Pair, ByVal W As LongPtr) As LongPtr

Private R As Pair
Private A() As String
Private P() As Pair
Private Mode As Long

'Called back while CallWindowProcW holds R, A or P ByRef: gives its String 500 characters.
Function Proc(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  If (Mode = 0) Then
    R.S = String$(500, "r")
  ElseIf (Mode = 1) Then
    A(1) = String$(500, "e")
  Else
    P(1).S = String$(500, "p")
  End If
  Proc = 1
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
      Call CallR(AddressOf Proc, 0, 1, R, 0)
      If (Len(R.S) <> 500) Then Bad = (Bad + 1)
    ElseIf (Mode = 1) Then
      A(1) = "t" & CStr(I Mod 10)
      Call CallA(AddressOf Proc, 0, 1, A, 0)
      If (Len(A(1)) <> 500) Then Bad = (Bad + 1)
    Else
      P(1).S = "t" & CStr(I Mod 10)
      Call CallP(AddressOf Proc, 0, 1, P, 0)
      If (Len(P(1).S) <> 500) Then Bad = (Bad + 1)
    End If
  Next I
  If (Bad = 0) Then Main = 1
End Function
