' Linux's version: memcpy gives back its first argument (here a String's UTF-16 characters), toupper has no
' UTF-16 form, so SameText (memmove) copies upper-case text over its first argument; labs(0) gives 0.
Option Explicit
Private Declare Function CopyText Lib "libc.so.6" Alias "memcpy" (ByVal Dest As String, ByVal Src As String, ByVal Bytes As LongPtr) As String
Private Declare Function SameText Lib "libc.so.6" Alias "memmove" (ByVal Dest As String, ByVal Src As String, ByVal Bytes As LongPtr) As String
Private Declare Function NoText Lib "libc.so.6" Alias "labs" (ByVal Number As LongPtr) As String

Sub Main()
  Dim B As String, R As String, X As String, L As String, V As Variant, I As Long
  Console.Show
  B = String$(8, "x")
  R = CopyText(B, "hello", 12)
  Console.WriteLine R & " " & Len(R) & " " & Len(B)
  X = "mixed"
  Console.WriteLine SameText(X & " case", "MIXED CASE", 20) & " " & X
  Console.WriteLine "[" & NoText(0) & "] " & Len(NoText(0))
  R = CopyText(B, ChrW$(0), 2)
  Console.WriteLine "[" & R & "] " & Len(R)
  L = String$(100000, "y")
  R = SameText(L, String$(100000, "Y"), 200000)
  Console.WriteLine Len(R) & " " & Left$(R, 3) & " " & Left$(L, 3)
  Call SameText(X, "MIXED", 10)
  Console.WriteLine X
  V = CopyText(B, "variant", 16)
  Console.WriteLine VarType(V) & " " & V
  For I = 1 To 200000
    R = SameText("abc" & I, UCase$("abc" & I), 6)
  Next I
  Console.WriteLine R
End Sub
