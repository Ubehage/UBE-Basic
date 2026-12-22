Attribute VB_Name = "Program"
'InStr with a fourth argument (vbBinaryCompare) in an empty text, or of an empty part, before checking the start, as
'with three (instr-empty-before-start): InStr(0, "abc", "", vbBinaryCompare) is 0 (VB6, measured 2026-12-22).
Option Explicit

'Returns InStr(Start, A, B, vbBinaryCompare), or e and the error's number.
Private Function FindBinary(ByVal Start As Long, ByVal A As String, ByVal B As String) As String
  On Error GoTo Failed
  FindBinary = CStr(InStr(Start, A, B, vbBinaryCompare))
  Exit Function
Failed:
  FindBinary = "e" & CStr(Err.Number)
End Function

Sub Main()
  Console.Show
  Console.WriteLine FindBinary(0, "abc", "") & " " & FindBinary(0, "", "b") & " " & FindBinary(0, "abc", "b") & " " & FindBinary(5, "abc", "")
End Sub
