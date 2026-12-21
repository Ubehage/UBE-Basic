Attribute VB_Name = "Program"
Option Explicit

'A DLL that moves the Strings it got from one place to another, in a program without callbacks (0.0.288): each place
'gets a String of its own with the text the DLL put there, every other place keeps its own, and nothing is freed twice
'(the loop would crash or the texts change). A record copied over another, a String copied over another (two
'arguments, then the same String twice), and elements of an array. memmove stands in for the DLL.

Private Type Two
  A As String
  B As String
End Type

Private Declare Function MoveR Lib "libc.so.6" Alias "memmove" (Dst As Two, Src As Two, ByVal N As LongPtr) As LongPtr
Private Declare Function MoveS Lib "libc.so.6" Alias "memmove" (Dst As String, Src As String, ByVal N As LongPtr) As LongPtr

Sub Main()
  Dim R1 As Two
  Dim R2 As Two
  Dim S As String
  Dim T As String
  Dim D(0 To 2) As String
  Dim I As Long
  Dim Fine As Boolean

  Console.Show
  Fine = True
  For I = 1 To 10000
    R1.A = "a" & CStr(I)
    R1.B = "b"
    R2.A = "c"
    R2.B = "d" & CStr(I)
    Call MoveR(R1, R2, 16)
    If ((R1.A <> "c") Or (R1.B <> ("d" & CStr(I))) Or (R2.A <> "c") Or (R2.B <> ("d" & CStr(I)))) Then Fine = False
    S = "s" & CStr(I)
    T = "t"
    Call MoveS(S, T, 8)
    If ((S <> "t") Or (T <> "t")) Then Fine = False
    Call MoveS(S, S, 8)
    If (S <> "t") Then Fine = False
    D(0) = "x"
    D(1) = "y" & CStr(I)
    D(2) = "z"
    Call MoveS(D(2), D(1), 8)
    If ((D(0) <> "x") Or (D(1) <> ("y" & CStr(I))) Or (D(2) <> ("y" & CStr(I)))) Then Fine = False
  Next I
  Console.WriteLine "moved: " & CStr(Fine) & " [" & R1.A & "] [" & R1.B & "] [" & S & "] [" & D(2) & "]"
  R1.A = "changed"
  R2.B = "other"
  D(1) = "one"
  Console.WriteLine "own Strings: [" & R1.A & "] [" & R1.B & "] [" & R2.A & "] [" & R2.B & "] [" & D(1) & "] [" & D(2) & "]"
End Sub
