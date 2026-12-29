Option Explicit
Private Declare Function Token Lib "msvcrt" Alias "wcstok_s" (ByVal Text As LongPtr, ByVal Delimiters As String, Context As String) As String

Function Main() As Long
  Dim Huge As String, Rest As String, Got As String
  On Error GoTo Failed
  Huge = String$(10000000, "h")
  Mid$(Huge, 9999990, 1) = "x"
  Rest = "old"
  Got = Token(StrPtr(Huge), "x", Rest)
  Main = 9
  Exit Function
Failed:
  If ((Err.Number = 7) And (Rest = "hhhhhhhhhh") And (Len(Got) = 0)) Then Main = 7 Else Main = 8
End Function
