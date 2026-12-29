Attribute VB_Name = "Module1"
Option Explicit

Private Trace As String

Private Function Note(ByVal Text As String, ByVal Value As Variant) As Variant
  Trace = Trace & Text
  Note = Value
End Function

Private Function Numbers(ByVal N As Long) As Long()
  Dim T() As Long
  Trace = Trace & "F"
  ReDim T(1 To 3)
  Numbers = T
End Function

Private Function Grid() As Long()
  Dim T() As Long
  Trace = Trace & "F"
  ReDim T(1 To 2, 1 To 2)
  Grid = T
End Function

Sub Main()
  Console.Show
  On Error Resume Next
  Trace = ""
  Numbers(1)(9) = "x"
  Console.WriteLine "a mismatch and range " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Numbers(1)(Note("i", "2")) = Note("v", 4)
  Console.WriteLine "b string index " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Numbers(1)(Note("i", "y")) = Note("v", 4)
  Console.WriteLine "c bad index " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Numbers(1)(Note("i", 2)) = Note("v", "z")
  Console.WriteLine "d bad value " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Grid()(Note("i", 1), Note("j", 2)) = Note("v", 4)
  Console.WriteLine "e two " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Numbers(Note("n", 1))(2) = Note("v", 4) + Numbers(Note("m", 1))(1)
  Console.WriteLine "f call in value " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Numbers(1)(Note("i", 2.5)) = Note("v", 2.5)
  Console.WriteLine "g halves " & Trace & " err " & CStr(Err.Number)
  Console.WriteLine "done"
End Sub
