Attribute VB_Name = "Module1"
Option Explicit

Private Trace As String

Private Function Note(ByVal Text As String, ByVal Value As Long) As Long
  Trace = Trace & Text
  Note = Value
End Function

Private Function Made(ByVal Text As String) As Item
  Trace = Trace & Text
  Set Made = New Item
  Made.Name = Text
End Function

Private Function Words(ByVal N As Long) As String()
  Dim T() As String
  Trace = Trace & "F"
  ReDim T(0 To 1)
  T(0) = "abc"
  Words = T
End Function

Private Function Values(ByVal N As Long) As Variant()
  Dim T() As Variant
  Trace = Trace & "F"
  ReDim T(0 To 1)
  Values = T
End Function

Private Function Items(ByVal N As Long) As Item()
  Dim T() As Item
  Trace = Trace & "F"
  ReDim T(0 To 1)
  Items = T
End Function

Sub Main()
  Console.Show
  On Error Resume Next
  Trace = ""
  Set Items(Note("n", 1))(Note("i", 1)) = Made("v")
  Console.WriteLine "a set " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Set Items(Note("n", 1))(Note("i", 5)) = Made("v")
  Console.WriteLine "b set out of range " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Values(Note("n", 1))(Note("i", 1)) = Note("v", 3)
  Console.WriteLine "c variant " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Set Values(Note("n", 1))(Note("i", 1)) = Made("v")
  Console.WriteLine "d variant set " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Words(Note("n", 1))(Note("i", 1)) = CStr(Note("v", 3))
  Console.WriteLine "e string " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Mid$(Words(Note("n", 1))(Note("i", 0)), Note("s", 2)) = CStr(Note("v", 3))
  Console.WriteLine "f mid " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Mid$(Words(Note("n", 1))(Note("i", 7)), Note("s", 2)) = CStr(Note("v", 3))
  Console.WriteLine "g mid out of range " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Words(Note("n", 1))(Note("i", 7)) = CStr(Note("v", 3))
  Console.WriteLine "h string out of range " & Trace & " err " & CStr(Err.Number)
  Console.WriteLine "done"
End Sub
