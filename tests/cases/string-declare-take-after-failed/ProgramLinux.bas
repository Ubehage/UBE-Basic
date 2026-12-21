' Linux's version: libc's wcstok in msvcrt's wcstok_s's place. wcstok reads 32-bit units (Linux's wchar_t), each two
' of the UTF-16 text's characters: the delimiter is the unit "hx" (the 9999989th and 9999990th characters), given as
' "hx" and a 0 unit, so the units hold a 32-bit 0 after it. wcstok gives the address of the 9999988-character token
' (about 20 MB, which the program's memory cannot hold twice) and points its context at the short rest, the last 10
' characters. The result's copy fails for memory, the ByRef String is still taken, and the statement fails with
' error 7 (exit 7; 8 when the rest was not taken).
Option Explicit
Private Declare Function Token Lib "libc.so.6" Alias "wcstok" (ByVal Text As LongPtr, ByVal Delimiters As String, Context As String) As String

Function Main() As Long
  Dim Huge As String, Rest As String, Got As String
  On Error GoTo Failed
  Huge = String$(10000000, "h")
  Mid$(Huge, 9999990, 1) = "x"
  Rest = "old"
  Got = Token(StrPtr(Huge), "hx" & ChrW$(0), Rest)
  Main = 9
  Exit Function
Failed:
  If ((Err.Number = 7) And (Rest = "hhhhhhhhhh") And (Len(Got) = 0)) Then Main = 7 Else Main = 8
End Function
