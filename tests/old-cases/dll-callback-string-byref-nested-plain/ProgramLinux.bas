Attribute VB_Name = "Program"
Option Explicit

'Linux's version: the C library's bsearch calls the procedure back, the variable its key.
'A callback assigns to a String the running DLL call holds ByRef, then calls a DLL that holds no String
'ByRef and calls back (0.0.288): the inner callback finds the String the program assigned and nothing is freed
'twice (before the fix the inner callback took the assignment for the DLL's text and the old String was freed
'again, 0xC0000374). Also with the inner callback assigning, and in 2000 rounds; then Strings made and freed to show that
'the heap is whole.

Private Declare Function CallS Lib "libc.so.6" Alias "bsearch" (S As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallV Lib "libc.so.6" Alias "bsearch" (ByVal K As LongPtr, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr

Private G As String
Private Seen As String
Private Assigns As Boolean

'Called back by the DLL call that holds nothing: reads G, and assigns it when Assigns is set.
Function Inner(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  Seen = G
  If Assigns Then G = "in" & G
  Inner = 0
End Function

'Called back while CallS holds G: assigns it, then calls the DLL that holds nothing.
Function Outer(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  G = "abc"
  Call CallV(0, 0, 1, 8, AddressOf Inner)
  Outer = 0
End Function

Sub Main()
  Dim I As Long
  Dim Bad As Long
  Dim T As String
  Dim U As String
  Console.Show
  G = String$(2, "q")
  Call CallS(G, 0, 1, 8, AddressOf Outer)
  Console.WriteLine "G [" & G & "] seen [" & Seen & "]"
  Assigns = True
  G = String$(2, "r")
  Call CallS(G, 0, 1, 8, AddressOf Outer)
  Console.WriteLine "G [" & G & "] seen [" & Seen & "]"
  T = String$(2, "x")
  U = String$(2, "y")
  Console.WriteLine "T [" & T & "] U [" & U & "]"
  For I = 1 To 2000
    Assigns = ((I Mod 2) = 0)
    G = String$((I Mod 7), "q")
    Call CallS(G, 0, 1, 8, AddressOf Outer)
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
