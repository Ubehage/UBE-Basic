Attribute VB_Name = "Program"
Option Explicit

'A String given ByVal to a DLL goes as a copy of the call's own, kept twice (the copy and the one compared after the
'call), so it needs twice its size in memory more during the call (0.0.288). In 64 MB: a String of 12 million
'characters (24 MB) cannot be copied, so the call fails with error 7 and is not made, and the String is kept; one of
'4 million characters (8 MB) is copied and the DLL gets all of it. lstrlenW is the DLL. Exit 1 when so.

Private Declare Function LenW Lib "kernel32" Alias "lstrlenW" (ByVal S As String) As Long

Function Main() As Long
  Dim S As String
  Dim Got As Long
  Dim Code As Long
  S = String$(12000000, "s")
  Got = -1
  On Error Resume Next
  Got = LenW(S)
  Code = Err.Number
  On Error GoTo 0
  If (Code <> 7) Or (Got <> -1) Or (Len(S) <> 12000000) Then
    Main = 10 + Code
    Exit Function
  End If
  S = String$(4000000, "s")
  Got = LenW(S)
  If (Got <> 4000000) Then
    Main = 3
    Exit Function
  End If
  Main = 1
End Function
