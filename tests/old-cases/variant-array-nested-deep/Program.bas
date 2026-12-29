' Arrays nested 50000 deep in a Variant (each level an Array of the next, a String, an object and a String()),
' copied twice and freed in the deepest frame a program can reach (Dive until error 28, then Act): before
' 0.0.188 the copy and the free used stack for every level and the program crashed (0xC00000FD; VB6 crashes too,
' measured 2026-12-15). Now nothing is lost: the copy has every level, every object ends once.
Option Explicit
Public Ended As Long
Dim Depth As Long
Dim Dove As Long
Dim Done As Boolean
Dim G As Variant
Dim H As Variant
Dim D As Variant
Dim S(1) As String
Dim Report As String

Sub Nest(V As Variant)
  Depth = (Depth + 1)
  S(0) = "s" & CStr(Depth)
  V = Array(Empty, "level " & CStr(Depth), New Thing, S)
  If (Depth < 50000) Then Nest V(0)
End Sub

Function Measure(V As Variant, ByVal Level As Long, Wrong As Long) As Long
  If (Not IsArray(V)) Then Exit Function
  If (V(1) <> ("level " & CStr(Level))) Then Wrong = (Wrong + 1)
  If (TypeName(V(2)) <> "Thing") Then Wrong = (Wrong + 1)
  If (V(3)(0) <> ("s" & CStr(Level))) Then Wrong = (Wrong + 1)
  Measure = (1 + Measure(V(0), (Level + 1), Wrong))
End Function

Sub Act()
  If Done Then Exit Sub
  Done = True
  Err.Clear
  H = G
  D = H
  Report = "copied " & CStr(Err.Number)
  D = Empty
  G = Empty
  Report = Report & ", freed " & CStr(Err.Number)
End Sub

Sub Dive()
  On Error Resume Next
  Dove = (Dove + 1)
  Dive
  Act
End Sub

Sub Main()
  Dim Wrong As Long
  Dim Levels As Long
  Console.Show
  S(1) = "t"
  Nest G
  Console.WriteLine "nest " & CStr(Depth) & " error " & CStr(Err.Number)
  Dive
  Console.WriteLine Report & "; deep: " & CStr(Dove > 10000)
  Console.WriteLine "G empty: " & CStr(IsEmpty(G)) & ", D empty: " & CStr(IsEmpty(D)) & ", ended " & CStr(Ended)
  Levels = Measure(H, 1, Wrong)
  Console.WriteLine "copy: levels " & CStr(Levels) & ", wrong " & CStr(Wrong)
  H = Empty
  Console.WriteLine "ended " & CStr(Ended)
End Sub
