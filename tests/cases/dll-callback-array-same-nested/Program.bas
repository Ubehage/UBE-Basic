Attribute VB_Name = "Program"
Option Explicit

'A callback gives the array the running DLL call holds ByRef to the DLL again (0.0.288): both calls work, each
'callback's assignment is kept, and nothing is freed twice (before the fix the inner call took the outer call's
'copy of the elements and the outer take read a null copy, 0xC0000005). VB6 (measured 2026-12-20) also lets the
'same array be passed again, without error. A String array and an array of records; once and in 2000 rounds, then
'Strings made and freed to show that the heap is whole.

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallA Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, A() As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CallP Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, P() As Pair, ByVal W As LongPtr) As LongPtr

Private A() As String
Private P() As Pair
Private Records As Boolean
Private Failed As Long

'Called back by the inner call: assigns the element.
Function Inner(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  If Records Then
    P(1).S = "inner" & P(1).S
  Else
    A(1) = "inner" & A(1)
  End If
  Inner = 1
End Function

'Called back by the outer call: assigns the element, then gives the same array to the DLL again.
Function Outer(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  On Error Resume Next
  If Records Then
    P(1).S = "outer" & P(1).S
    Call CallP(AddressOf Inner, 0, 1, P, 0)
  Else
    A(1) = "outer" & A(1)
    Call CallA(AddressOf Inner, 0, 1, A, 0)
  End If
  If (Err.Number <> 0) Then Failed = (Failed + 1)
  Outer = 1
End Function

Sub Main()
  Dim I As Long
  Dim Bad As Long
  Dim T As String
  Dim U As String
  Console.Show
  ReDim A(0 To 2)
  ReDim P(0 To 2)
  A(1) = String$(2, "a")
  Call CallA(AddressOf Outer, 0, 1, A, 0)
  Console.WriteLine "array [" & A(1) & "]"
  Records = True
  P(1).S = String$(2, "p")
  Call CallP(AddressOf Outer, 0, 1, P, 0)
  Console.WriteLine "records [" & P(1).S & "]"
  T = String$(2, "x")
  U = String$(2, "y")
  Console.WriteLine "T [" & T & "] U [" & U & "]"
  For I = 1 To 2000
    Records = ((I Mod 2) = 0)
    T = String$((I Mod 7), "q")
    If Records Then
      P(1).S = T
      Call CallP(AddressOf Outer, 0, 1, P, 0)
      If (P(1).S <> ("innerouter" & T)) Then Bad = (Bad + 1)
    Else
      A(1) = T
      Call CallA(AddressOf Outer, 0, 1, A, 0)
      If (A(1) <> ("innerouter" & T)) Then Bad = (Bad + 1)
    End If
  Next I
  For I = 1 To 100000
    T = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "rounds wrong " & CStr(Bad) & " failed " & CStr(Failed) & " " & CStr(Len(T))
End Sub
