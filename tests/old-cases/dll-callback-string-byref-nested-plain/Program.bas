Attribute VB_Name = "Program"
Option Explicit

'A callback assigns to a String the running DLL call holds ByRef, then calls a DLL that holds no String
'ByRef and calls back (0.0.288): the inner callback finds the String the program assigned and nothing is freed
'twice (before the fix the inner callback took the assignment for the DLL's text and the old String was freed
'again, 0xC0000374). Also with the inner callback assigning, and in 2000 rounds; then Strings made and freed to show that
'the heap is whole.

Private Declare Function CallS Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, S As String, ByVal W As LongPtr) As LongPtr
Private Declare Function CallV Lib "user32" Alias "CallWindowProcW" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal K As LongPtr, ByVal W As LongPtr) As LongPtr

Private G As String
Private Seen As String
Private Assigns As Boolean

'Called back by the DLL call that holds nothing: reads G, and assigns it when Assigns is set.
Function Inner(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  Seen = G
  If Assigns Then G = "in" & G
  Inner = 1
End Function

'Called back while CallS holds G: assigns it, then calls the DLL that holds nothing.
Function Outer(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  G = "abc"
  Call CallV(AddressOf Inner, 0, 1, 0, 0)
  Outer = 1
End Function

Sub Main()
  Dim I As Long
  Dim Bad As Long
  Dim T As String
  Dim U As String
  Console.Show
  G = String$(2, "q")
  Call CallS(AddressOf Outer, 0, 1, G, 0)
  Console.WriteLine "G [" & G & "] seen [" & Seen & "]"
  Assigns = True
  G = String$(2, "r")
  Call CallS(AddressOf Outer, 0, 1, G, 0)
  Console.WriteLine "G [" & G & "] seen [" & Seen & "]"
  T = String$(2, "x")
  U = String$(2, "y")
  Console.WriteLine "T [" & T & "] U [" & U & "]"
  For I = 1 To 2000
    Assigns = ((I Mod 2) = 0)
    G = String$((I Mod 7), "q")
    Call CallS(AddressOf Outer, 0, 1, G, 0)
    If Assigns Then
      If (G <> "inabc") Then Bad = (Bad + 1)
    ElseIf (G <> "abc") Then
      Bad = (Bad + 1)
    End If
  Next I
  For I = 1 To 100000
    T = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "rounds wrong " & CStr(Bad) & " " & CStr(Len(T))
End Sub
