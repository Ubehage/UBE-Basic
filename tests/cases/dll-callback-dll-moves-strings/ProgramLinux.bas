Attribute VB_Name = "Program"
Option Explicit

'A DLL moves the Strings it got between its slots (0.0.288): it swaps two ByRef Strings, gives one String's text to
'the other and points the first at text of its own, swaps the Strings of two records, and rotates and reverses the
'elements of a String array given whole (as a sort does). Every place gets the text the DLL left in its slot, and
'no text is read after it was freed: 2000 rounds with Strings of changing lengths, then the heap is checked.
'libc's bsearch stands in for the DLL: its compare callback does the DLL's part on the key and the element it
'got (two Strings or records given as key and base, or the array and 0).

Private Type Pair
  N As Long
  S As String
End Type

Private Declare Function CallSS Lib "libc.so.6" Alias "bsearch" (S As String, T As String, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallRR Lib "libc.so.6" Alias "bsearch" (R As Pair, Q As Pair, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function CallA Lib "libc.so.6" Alias "bsearch" (A() As String, ByVal Base As LongPtr, ByVal Count As LongPtr, ByVal Size As LongPtr, ByVal Compare As LongPtr) As LongPtr
Private Declare Function PokePtr Lib "libc.so.6" Alias "memmove" (ByVal Dst As LongPtr, Src As LongPtr, ByVal N As LongPtr) As LongPtr
Private Declare Function PeekPtr Lib "libc.so.6" Alias "memmove" (Dst As LongPtr, ByVal Src As LongPtr, ByVal N As LongPtr) As LongPtr

Private G As String
Private H As String
Private R As Pair
Private Q As Pair
Private D() As String
Private Mode As Long
Private Texts(0 To 15) As Byte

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

'The DLL's part (by Mode) on what it got (Got1, Got2): 1 swaps, 2 gives the first String's text to the second and
'points the first at text of its own ("dll"), 3 swaps the records' Strings, 4 rotates the array's five elements
'(each gets the next one's text), 5 reverses them.
Sub Moved(ByVal Got1 As LongPtr, ByVal Got2 As LongPtr)
  Dim Block As LongPtr
  Dim Data As LongPtr
  Dim First As LongPtr
  Dim I As Long
  Select Case Mode
    Case 1
      Swap Got1, Got2
    Case 2
      Call PeekPtr(First, Got1, 8)
      Call PokePtr(Got2, First, 8)
      Call PokePtr(Got1, VarPtr(Texts(8)), 8)
    Case 3
      Swap (Got1 + 8), (Got2 + 8)
    Case Else
      'The variable holds the array's SAFEARRAY; its elements' address is 16 bytes into it.
      Call PeekPtr(Block, Got1, 8)
      Call PeekPtr(Data, (Block + 16), 8)
      If (Mode = 4) Then
        For I = 0 To 3
          Swap (Data + (I * 8)), (Data + ((I + 1) * 8))
        Next I
      Else
        Swap Data, (Data + 32)
        Swap (Data + 8), (Data + 24)
      End If
  End Select
End Sub

'Gives a turn's text: a letter, the turn's number and a length that changes from turn to turn.
Function Made(ByVal Letter As String, ByVal Turn As Long) As String
  Made = Letter & CStr(Turn) & String$(((Turn Mod 13) * 7), Letter)
End Function

'Runs a mode in turn Turn; returns what the places hold.
Function Run(ByVal Turn As Long) As String
  Dim I As Long
  Dim Result As String
  G = Made("g", Turn)
  H = Made("h", Turn)
  R.S = Made("r", Turn)
  Q.S = Made("q", Turn)
  For I = 0 To 4
    D(I) = Made(Chr$(97 + I), Turn)
  Next I
  Select Case Mode
    Case 1, 2
      Call CallSS(G, H, 1, 16, AddressOf Proc)
      Result = Left$(G, 5) & " " & Left$(H, 5)
    Case 3
      Call CallRR(R, Q, 1, 16, AddressOf Proc)
      Result = Left$(R.S, 5) & " " & Left$(Q.S, 5)
    Case Else
      Call CallA(D, 0, 1, 8, AddressOf Proc)
      For I = 0 To 4
        Result = Result & Left$(D(I), 5) & " "
      Next I
  End Select
  Run = Result
End Function

'Returns what Run must give in turn Turn.
Function Expected(ByVal Turn As Long) As String
  Dim I As Long
  Dim Result As String
  Select Case Mode
    Case 1
      Expected = Left$(Made("h", Turn), 5) & " " & Left$(Made("g", Turn), 5)
    Case 2
      Expected = "dll " & Left$(Made("g", Turn), 5)
    Case 3
      Expected = Left$(Made("q", Turn), 5) & " " & Left$(Made("r", Turn), 5)
    Case 4
      For I = 0 To 4
        Result = Result & Left$(Made(Chr$(97 + ((I + 1) Mod 5)), Turn), 5) & " "
      Next I
      Expected = Result
    Case Else
      For I = 0 To 4
        Result = Result & Left$(Made(Chr$(101 - I), Turn), 5) & " "
      Next I
      Expected = Result
  End Select
End Function

Sub Main()
  Dim I As Long
  Dim Bad As Long
  Dim T1 As String
  Dim T2 As String
  Console.Show
  Texts(8) = 100
  Texts(10) = 108
  Texts(12) = 108
  ReDim D(0 To 4)
  For Mode = 1 To 5
    Console.WriteLine CStr(Mode) & " " & Run(1)
  Next Mode
  For I = 1 To 2000
    For Mode = 1 To 5
      If (Run(I) <> Expected(I)) Then Bad = (Bad + 1)
    Next Mode
  Next I
  Console.WriteLine "rounds wrong " & CStr(Bad)
  'The heap is whole: Strings made now do not share blocks, and many more are made and freed.
  T1 = String$(5, "a")
  T2 = String$(5, "b")
  For I = 1 To 100000
    T1 = Space$(I Mod 37) & "x"
  Next I
  Console.WriteLine "shared " & CStr(StrPtr(T1) = StrPtr(T2)) & " " & CStr(Len(T1)) & " [" & T2 & "]"
End Sub
