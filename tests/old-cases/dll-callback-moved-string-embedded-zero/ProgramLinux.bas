Attribute VB_Name = "Program"
Option Explicit

'A DLL moves Strings that hold a character 0 between its slots (0.0.288, review rev288e fault 3): it swaps two ByRef
'Strings, gives one String's text to the other, and rotates a String array's elements. Each place gets the whole text
'the DLL left in its slot, its length included, not the text up to the 0. 200 rounds, then the heap is checked.
'libc's bsearch stands in for the DLL: its compare callback does the DLL's part on the key and the element
'it got (the two Strings given as key and base, or the array and 0).

Private Declare Function CallSS Lib "libc.so.6" Alias "bsearch" (S As String, T As String, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallA Lib "libc.so.6" Alias "bsearch" (A() As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function PokePtr Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekPtr Lib "libc.so.6" Alias "memmove" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr

Private G As String
Private H As String
Private D() As String
Private Mode As Long

'Called back by bsearch with the key and the element.
Function Proc(ByVal Key As LongPtr, ByVal Element As LongPtr) As Long
  Moved Key, Element
  Proc = 0
End Function

'Swaps the Strings at two addresses.
Sub Swap(ByVal AtA As LongPtr, ByVal AtB As LongPtr)
  Dim A As LongPtr
  Dim B As LongPtr
  Call PeekPtr(A, AtA, 8)
  Call PeekPtr(B, AtB, 8)
  Call PokePtr(AtA, B, 8)
  Call PokePtr(AtB, A, 8)
End Sub

'The DLL's part (by Mode) on what it got: 1 swaps, 2 gives the first String's text to the second as well, 3 rotates
'the array's three elements (each gets the next one's text).
Sub Moved(ByVal Got1 As LongPtr, ByVal Got2 As LongPtr)
  Dim Block As LongPtr
  Dim Data As LongPtr
  Dim First As LongPtr
  Select Case Mode
    Case 1
      Swap Got1, Got2
    Case 2
      Call PeekPtr(First, Got1, 8)
      Call PokePtr(Got2, First, 8)
    Case 3
      'The variable holds the array's SAFEARRAY; its elements' address is 16 bytes into it.
      Call PeekPtr(Block, Got1, 8)
      Call PeekPtr(Data, (Block + 16), 8)
      Swap Data, (Data + 8)
      Swap (Data + 8), (Data + 16)
  End Select
End Sub

'Shows a String: its length and its characters, a 0 as "~".
Function Shown(ByVal S As String) As String
  Shown = CStr(Len(S)) & ":" & Replace(S, ChrW(0), "~")
End Function

'Runs the three modes once; returns what the places hold.
Function Run(ByVal Turn As Long) As String
  Dim T As String
  T = CStr(Turn Mod 7)
  Mode = 1
  G = "ab" & ChrW(0) & "cd" & T
  H = "xy" & ChrW(0) & ChrW(0) & "z12" & T
  Call CallSS(G, H, 1, 8, AddressOf Proc)
  Run = Shown(G) & " " & Shown(H)
  Mode = 2
  G = "ab" & ChrW(0) & "cd" & T
  H = "x"
  Call CallSS(G, H, 1, 8, AddressOf Proc)
  Run = Run & " | " & Shown(G) & " " & Shown(H)
  Mode = 3
  ReDim D(0 To 2)
  D(0) = "a" & ChrW(0) & "a" & T
  D(1) = "bb" & ChrW(0) & ChrW(0) & "b" & T
  D(2) = ChrW(0) & "c" & T
  Call CallA(D, 0, 1, 8, AddressOf Proc)
  Run = Run & " | " & Shown(D(0)) & " " & Shown(D(1)) & " " & Shown(D(2))
End Function

Sub Main()
  Dim Turn As Long
  Dim Bad As Long
  Dim Want As String
  Dim T1 As String
  Dim T2 As String
  Dim I As Long
  Console.Show
  Console.WriteLine Run(0)
  For Turn = 1 To 200
    Want = Replace(Run(0), "0", CStr(Turn Mod 7))
    If (Run(Turn) <> Want) Then Bad = (Bad + 1)
  Next Turn
  Console.WriteLine "rounds wrong " & CStr(Bad)
  'The heap is whole: Strings made now do not share blocks, and many more are made and freed.
  T1 = String$(5, "a")
  T2 = String$(5, "b")
  For I = 1 To 100000
    T1 = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "shared " & CStr(StrPtr(T1) = StrPtr(T2)) & " " & CStr(Len(T1)) & " [" & T2 & "]"
End Sub
