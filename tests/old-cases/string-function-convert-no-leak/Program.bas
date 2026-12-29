Option Explicit

'Gives a number's text with spaces, a new String each time.
Private Function Txt(ByVal K As Long) As String
  Txt = CStr(K) & " "
End Function

'Text read as a string function's number and numbers made a string function's text, 300000 times; exit 1 when all
'matched and the last error is 13.
Function Main() As Long
  Dim I As Long, S As String, Cnt As Long
  On Error Resume Next
  For I = 1 To 300000
    S = Mid$(Left$("abcdef", Txt(4)), Txt(2), Txt(2)) & Left$(I, 1) & UCase$(True) & Hex$(Txt(255)) & Mid$(1.5, 2)
    If (S = ("bc" & Left$(CStr(I), 1) & "TRUEFF.5")) Then Cnt = Cnt + 1
    S = Left$(Txt(1) & "x", Txt(0) & "q")
    S = Chr$(Txt(70000))
    S = Left$(Txt(3), Txt(1) & "z")
  Next I
  If ((Cnt = 300000) And (Err.Number = 13)) Then Main = 1
End Function
