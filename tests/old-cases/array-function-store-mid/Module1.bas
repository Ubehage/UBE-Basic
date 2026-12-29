Attribute VB_Name = "Module1"
Option Explicit

Private Trace As String

Private Function Note(ByVal Text As String, ByVal Value As Long) As Long
  Trace = Trace & Text
  Note = Value
End Function

Private Function Words(ByVal N As Long) As String()
  Dim T() As String
  Trace = Trace & "F"
  ReDim T(0 To 1)
  T(0) = "abc"
  Words = T
End Function

Sub Main()
  Console.Show
  On Error Resume Next
  Trace = ""
  Mid$(Words(Note("n", 1))(Note("i", 0)), Note("s", 2), Note("l", 1)) = CStr(Note("v", 3))
  Console.WriteLine "a length " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Mid$(Words(Note("n", 1))(Note("i", 0)), Note("s", 9)) = CStr(Note("v", 3))
  Console.WriteLine "b start past end " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Mid$(Words(Note("n", 1))(Note("i", 0)), Note("s", 0)) = CStr(Note("v", 3))
  Console.WriteLine "c start 0 " & Trace & " err " & CStr(Err.Number)
  Err.Clear
  Trace = ""
  Mid$(Words(Note("n", 1))(Note("i", 1)), Note("s", 1)) = CStr(Note("v", 3))
  Console.WriteLine "d empty element " & Trace & " err " & CStr(Err.Number)
  Console.WriteLine "done"
End Sub
