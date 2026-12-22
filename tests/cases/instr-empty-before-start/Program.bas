Attribute VB_Name = "Program"
'InStr in an empty text, or of an empty part, before checking the start: InStr(0, "abc", "") is 0 and
'InStr(0, "", "b") is 0 without an error; a start below 1 is error 5 only when both have characters (VB6, measured
'2026-12-22). The three-argument InStr only, which 0.0.295 compiled (it gave error 5 for the first two).
Option Explicit

'Returns InStr(Start, A, B), or e and the error's number.
Private Function Find(ByVal Start As Long, ByVal A As String, ByVal B As String) As String
  On Error GoTo Failed
  Find = CStr(InStr(Start, A, B))
  Exit Function
Failed:
  Find = "e" & CStr(Err.Number)
End Function

Sub Main()
  Console.Show
  Console.WriteLine Find(0, "abc", "") & " " & Find(-5, "abc", "") & " " & Find(0, "", "b") & " " & Find(0, "", "") & " " & Find(0, "abc", "b") & " " & Find(-1, "abc", "b") & " " & Find(4, "abc", "") & " " & Find(5, "abc", "")
End Sub
