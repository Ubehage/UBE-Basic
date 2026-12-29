Option Explicit
Private Declare Function lstrcpyW Lib "kernel32" (ByVal Dest As String, ByVal Src As String) As String
Private Declare Function CharUpperW Lib "user32" (ByVal Text As String) As String
Private Declare Function NoText Lib "kernel32" Alias "lstrlenW" (ByVal Text As String) As String

Sub Main()
  Dim B As String, R As String, X As String, L As String, V As Variant, I As Long
  Console.Show
  B = String$(8, "x")
  R = lstrcpyW(B, "hello")
  Console.WriteLine R & " " & Len(R) & " " & Len(B)
  X = "mixed"
  Console.WriteLine CharUpperW(X & " case") & " " & X
  Console.WriteLine "[" & NoText("") & "] " & Len(NoText(""))
  R = lstrcpyW(B, "")
  Console.WriteLine "[" & R & "] " & Len(R)
  L = String$(100000, "y")
  R = CharUpperW(L)
  Console.WriteLine Len(R) & " " & Left$(R, 3) & " " & Left$(L, 3)
  Call CharUpperW(X)
  Console.WriteLine X
  V = lstrcpyW(B, "variant")
  Console.WriteLine VarType(V) & " " & V
  For I = 1 To 200000
    R = CharUpperW("abc" & I)
  Next I
  Console.WriteLine R
End Sub
